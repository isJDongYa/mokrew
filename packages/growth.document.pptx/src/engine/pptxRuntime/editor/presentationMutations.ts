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
import {
  readChartAppearance, readChartExtension, readChartSource, readDrawing3d, readIconPaint,
  readPaper, readShapeGeometry, readShapeMerge,
} from './commandInputs.js';
import { omitUndefined, optionalField, itemAt, isList, isObject } from '@mokrew/contracts/field-values';
import type { PresentationParagraph } from '../presentation/drawingModel.js';
import { type PresentationCell, type EditParagraph, type PresentationRow, isPresentationTable } from '../presentationTypes.js';
import { tableItem } from '../ast/tableStructure.js';
import { pptxDictionary } from '../ast/dictionary.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { isSealedPptxSnapshot } from '../ast/immutable.js';
import { chartSourceOwners } from '../ast/chartSharing.js';
import { editShowExtensions } from '../presentation/showExtensions.js';
import { editChartExtension } from './chartExtensions.js';
import { setDrawingDesign } from '../ast/designMetadata.js';
import { posix } from 'node:path';
import { checkWorkbookInputs } from '../ast/workbookDependencies.js';
import { editChartWorkbookAst } from '@mokrew/document/drawing/chart-workbook';
import { checkDrawingLocks } from '../ast/drawingLocks.js';
import { validateChartSeries } from '../presentation/editorChart.js';
import { planWholeText, replaceDrawingText } from './wholeText.js';
import { extensionChange } from './drawingExtensions.js';
import { duplicatePptxAstDrawing, retainedDrawingOwner } from './duplicateShape.js';
import { editPptxAstMergeShapes } from './mergeShapes.js';
import { addPptxAstTable } from './addTable.js';
import { addPptxAstDrawing } from './addDrawing.js';
import { editPptxSlideFooter } from './slideFooter.js';
import { addPptxAstAttachment } from './addAttachment.js';
import { deletePptxAstShape } from './deleteShape.js';
import { addPptxAstInk } from './ink.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { isStraightDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import { pptxTableThemeColors } from '../presentation/drawingModel.js';
import { normalizePptxTablePaint, pptxTablePaintRegion, type TableSlot, type TablePaint, type TableCellPatch } from '../presentation/tablePaint.js';
import { inheritedPptxSlideElements } from '../presentation/presentationModel.js';
import { addPptxAstLayoutSlide, setPptxAstSlideLayout } from './slideLayout.js';
import { editPptxAstMasterDesign } from './masterDesign.js';
import { editPptxAstThemeDesign, pptxThemeDesignCommands } from './themeDesign.js';
import { pptxMasterDesignCommands } from '../ast/masterDesign.js';
import { SLIDE_SIZE_TYPES } from '../presentation/editorConstants.js';
import { resizePptxFrames } from './slideSize.js';
import { editPptxAuxiliaryPaper } from './auxiliaryPaper.js';
import { dataSeriesAppearance, appendChartSourceRows, pptxSeriesForWorkbookCells, capturePptxChartWorkbookCells, editPptxAstChartSeries, updatePptxNativeChartCache } from './chartSeries.js';
import { canUsePptxLogScale, isPptxChartAppearanceCommand } from '../ast/chartAppearance.js';
import { editPptxAstChartAppearance } from './chartAppearance.js';
import { addPptxAstChart } from './addChart.js';
import { deletePptxAstSlide, duplicatePptxAstSlide, movePptxAstSlides } from '../ast/slideLifecycle.js';
import { withModelFieldOfView } from '../ast/model3d.js';
import { setPptxAstViewProperties } from '../ast/viewProperties.js';
import { PPTX_DEFAULTS_NODE } from '../ast/documentDefaults.js';
import { editDocumentDefaults } from './documentDefaults.js';
import {
  allocatePptxPresentationPropertiesPath, DEFAULT_PPTX_PRINT_PROPERTIES, PPTX_HANDOUT_COUNTS,
  PPTX_PRINT_PROPERTIES_NODE, pptxHandoutPrintLayout,
} from '../ast/printProperties.js';
import { editPptxAstShowOrganization } from '../ast/showOrganization.js';
import { pastePptxAstTableRange } from '../ast/tableRange.js';
import { paintPptxAstShapeAnimation, pastePptxAstShapes } from './clipboardPaste.js';
import { paintPptxAstShapeFormat, templateAppearance } from './shapeFormatBrush.js';
import { applyPptxAstSlideTransition } from '../ast/slideTransition.js';
import { type ProjectedTransition, editPptxTransitionMarkup, emptyPptxTransitionMarkup, projectPptxTransitionMarkup,
  validatePptxMorphOption } from '../ast/transitionMarkup.js';
import { PPTX_STANDARD_TRANSITION_TYPES, validatePptxTransitionEffect,
  editablePptxExtensionTransition, patchPptxTransition, validatePptxExtensionTransition } from '../presentation/transitionValidation.js';
import { editPptxAstImageProperties } from './imageProperties.js';
import { editPptxDrawing3d } from './drawing3d.js';
import { diagramEditCommands, editPptxDiagramAst, splitPptxDiagramAst } from './diagram.js';
import { createPptxAstDiagram } from './diagramCreation.js';
import { pptxDrawingMarkupProfile } from '../ast/drawingCreation.js';
import { editPptxAstIconPaint } from './iconPaint.js';
import { editPptxAstPictureSources } from './pictureSources.js';
import { editPptxShapeGeometry, isPptxShapeGeometryEdit } from './shapeAdjustment.js';
import { importPptxPictureSlides } from './pictureSlideImport.js';
import { editPptxAstMediaProperties } from '../ast/mediaProperties.js';
import { editPptxAstAnimation, withPptxMediaTiming } from './interactiveAnimations.js';
import { copyPptxTextBodies, editPptxAstTextRange, pptxCellTextRangeCommands, projectPptxCellTextRange, projectPptxLayoutMarkup } from './textRange.js';
import { editPptxAstShapeTreeStructure } from '../ast/shapeTreeStructure.js';
import { arrangePptxAstShapes } from '../ast/shapeArrangement.js';
import { editPptxAstTableStructure, pptxTableGridDelta, withPptxSlideTable, withTableCellText } from '../ast/tableStructure.js';
import { pptxTableMarginInEmu, validatePptxTableTrackSizes } from '../presentation/tableTracks.js';
import { editPptxAstLegacyComment } from '../ast/legacyComments.js';
import { PPTX_DRAWING_ACTION_DEFAULTS, PPTX_RELATIVE_SHAPE_ACTIONS, readPptxActionSetting, localPptxFileAction } from '../ast/drawingAction.js';
import { validateSafePptxHyperlinkTarget } from '../presentation/editorTextTransition.js';
import { replacePptxParagraphText } from '../ast/replaceTextRuns.js';
import { pptxAspectRatioMatches } from '../presentation/aspectRatio.js';
import { resolveSlideGeometry as resolveDrawingShapeGeometry } from '../presentation/slideGeometry.js';
import { normalizeSlideBackground } from '../presentation/slideBackground.js';
import { normalizePictureFillPlacement, type ShapePictureFill, type PictureFillAsset } from '../ast/pictureFills.js';
import { stagePptxPictureFill } from './shapePictureFill.js';
import { editPptxAstModernComment } from './modernComments.js';
import { assertPptxPresentationAst } from '../ast/model.js';
import { isPptxDrawingEffect, normalizePptxDrawingEffect, pptxDrawingEffectAppearance,
  pptxDrawingEffectOrder } from '../presentation/drawingEffectValues.js';

type EditOptions = import('./transaction.js').TransactionOptions & {
  sourceEntries?: OoxmlArchiveEntries;
  clock?: { now(): Date };
};
type ShapeTarget = ReturnType<typeof shapeContext>;
type DrawingPatch = { -readonly [K in keyof PresentationDrawing]?: PresentationDrawing[K] };
type ShapeAction = { -readonly [K in keyof NonNullable<PresentationDrawing['clickAction']>]?: NonNullable<PresentationDrawing['clickAction']>[K] };
type ChartOwnerOptions = {
  detached?: boolean; workbookPart?: string; syncedBook?: PresentationDrawing['workbookAst'];
  publication?: NonNullable<PresentationEdit['sharedBinding']>['publication'];
};
type ShapeGeometry = Pick<PresentationDrawing,'bounds'|'rotation'>;

export function applyPptxAstCommand(ast: PresentationSnapshot, command: PresentationEdit, options: EditOptions = {}) {
  assertPptxPresentationAst(ast);
  // These commands each have one handler. Route them directly, inside
  // the same transaction and lock checks as other presentation commands.
  switch (command.kind) {
    case 'presentation.setShapeTransform':
      return setShapeTransform(ast, command);
    case 'presentation.setChartData':
      return setChartData(ast, command);
    case 'presentation.setShapeHidden':
    case 'presentation.setShapeName':
    case 'presentation.setShapeLocks':
    case 'presentation.setShapeDecorative':
      return setShapeMetadata(ast, command);
    case 'presentation.setShapesHidden':
      return setShapesHidden(ast, command);
    case 'presentation.setSlideMasterShapes':
    case 'presentation.setSlideHidden':
      return setSlideVisibility(ast, command);
    default:
      return applyPresentationEdit(ast, command, options);
  }
}

type MutationResult = import('./changePlan.js').EditChange & {
  ast: PresentationSnapshot;
  changed: boolean;
  inverse?: PresentationEdit;
  reportChangedParts?: boolean;
};

function applyPresentationEdit(ast: PresentationSnapshot, command: PresentationEdit, options: EditOptions): MutationResult | undefined {
  const entries = options.sourceEntries ?? new Map<string,Uint8Array>();
  if (command.kind === 'presentation.moveSlide' || command.kind === 'presentation.moveSlides') return movePptxAstSlides(ast, command);
  if (command.kind === 'presentation.addSlide') return addPptxAstLayoutSlide(ast, command, entries);
  if (command.kind === 'presentation.importPictureSlides') return importPptxPictureSlides(ast, command, entries);
  if (command.kind === 'presentation.duplicateSlide') return duplicatePptxAstSlide(ast, command, copyPptxTextBodies);
  if (command.kind === 'presentation.duplicateShape') return duplicatePptxAstDrawing(ast, command, options);
  if (command.kind === 'presentation.mergeShapes') return editPptxAstMergeShapes(ast, readShapeMerge(command));
  if (command.kind === 'presentation.addInk') return addPptxAstInk(ast, command);
  if (command.kind === 'presentation.deleteShape' || command.kind === 'presentation.eraseInk') return deletePptxAstShape(ast, command);
  if (command.kind === 'presentation.deleteSlide') return deletePptxAstSlide(ast, command);
  if (command.kind === 'presentation.setSlideLayout') return setPptxAstSlideLayout(ast, command, entries);
  if (command.kind === 'presentation.setSlideFooter') return editPptxSlideFooter(ast, command, entries);
  if (pptxMasterDesignCommands.has(command.kind)) return editPptxAstMasterDesign(ast, command, entries);
  if (pptxThemeDesignCommands.has(command.kind)) return editPptxAstThemeDesign(ast, command, entries);
  if (command.kind === 'presentation.setViewProperties') return setPptxAstViewProperties(ast, command);
  if (command.kind === 'presentation.setDocumentDefaults') {
    const { presentation, changed } = editDocumentDefaults(ast,command);
    if (!changed.length) return noChange(ast);
    return rootChange(ast, {
      nodeId:PPTX_DEFAULTS_NODE, dirtyFields:changed, presentation,
      structuralChange:{kind:'property',nodeId:PPTX_DEFAULTS_NODE,property:'documentDefaults',fields:changed},
      inverse:{kind:'pptx.internal.restore',commandKind:command.kind},
    });
  }
  if (command.kind === 'presentation.setPrintProperties' || command.kind === 'presentation.setHandoutLayout') {
    return setPrintProperties(ast, command);
  }
  if (command.kind === 'presentation.setAuxiliaryMasterPlaceholder' || command.kind === 'presentation.setHandoutPaper') {
    const update = editPptxAuxiliaryPaper(ast.presentation, readPaper(command));
    if (!update) return noChange(ast);
    const { edit, nodeId, field, before, after, presentation } = update;
    const result = rootChange(ast, {
      nodeId, dirtyFields: [field], presentation,
      structuralChange: { kind: 'property', nodeId, property: field, before, after },
      inverse: { kind: 'pptx.internal.restore', commandKind: command.kind },
    });
    return Object.freeze({
      ...result, reportChangedParts: true,
      ast: Object.freeze({ ...result.ast, auxiliaryPaperEdits: Object.freeze([...(ast.auxiliaryPaperEdits ?? []), edit]) }),
    });
  }
  if (command.kind === 'presentation.pasteTableRange') return pastePptxAstTableRange(ast, command);
  const fragment = options.clipboardFragment && 'manifest' in options.clipboardFragment ? options.clipboardFragment : undefined;
  if (command.kind === 'presentation.pasteShapes') return pastePptxAstShapes(ast, command, entries, fragment);
  if (command.kind === 'presentation.paintShapeAnimation') return paintPptxAstShapeAnimation(ast, command, entries, fragment);
  if (command.kind === 'presentation.paintShapeFormat') return paintPptxAstShapeFormat(ast, command, entries, fragment);
  if (command.kind === 'presentation.addTable') return addPptxAstTable(ast, command);
  if (command.kind === 'presentation.addAttachment') return addPptxAstAttachment(ast, command, entries);
  if (command.kind === 'presentation.setSvgPaint') return editPptxAstIconPaint(ast, readIconPaint(command), entries);
  if (command.kind === 'presentation.insertMath' && command.range !== undefined) {
    return editPptxAstTextRange(ast, command, entries);
  }
  const added = addPptxAstDrawing(ast, command, entries);
  if (added) return added;
  const tableStructure = editPptxAstTableStructure(ast, command, options.allocateTableTrack);
  if (tableStructure) return tableStructure;
  const legacyComment = editPptxAstLegacyComment(ast, command, options);
  if (legacyComment) return legacyComment;
  const modernComment = editPptxAstModernComment(ast, command, options);
  if (modernComment) return modernComment;
  const imageProperties = editPptxAstImageProperties(ast, command);
  if (imageProperties) return imageProperties;
  if (command.kind==='presentation.replaceImage' && command.nodeId!==undefined) {
    return setDiagram(ast,command,entries);
  }
  const pictureSources = editPptxAstPictureSources(ast, command, entries);
  if (pictureSources) return pictureSources;
  const mediaProperties = editPptxAstMediaProperties(ast, command, entries);
  if (mediaProperties) {
    const timing = 'structuralChanges' in mediaProperties && mediaProperties.structuralChanges.find(change => change.property === 'playback');
    if (!timing) return mediaProperties;
    const { slide, element } = shapeContext(ast, command.slideId, command.shapeId);
    return withPptxMediaTiming(mediaProperties, slide.id, element.id, element.playback);
  }
  if (command.cellId !== undefined && pptxCellTextRangeCommands.has(command.kind)) return setTableCellTextRange(ast, command);
  const text = editPptxAstTextRange(ast, command, entries);
  if (text) return text;
  const animation = editPptxAstAnimation(ast, command);
  if (animation) return animation;
  const shapeTreeStructure = editPptxAstShapeTreeStructure(ast, command);
  if (shapeTreeStructure) return shapeTreeStructure;
  const arrangement = arrangePptxAstShapes(ast, command);
  if (arrangement) return arrangement;
  const showOrganization = editPptxAstShowOrganization(ast, command);
  if (showOrganization) return showOrganization;
  if (command.kind === 'presentation.replaceText' || command.kind === 'presentation.replaceTextMatch') return replaceText(ast, command);
  if (command.kind === 'presentation.setSlideBackground' && (command.masterPartPath !== undefined || command.layoutPartPath !== undefined)) {
    return editPptxAstMasterDesign(ast, command, entries);
  }
  if (command.kind === 'presentation.setSlideBackground' || command.kind === 'presentation.setSlideBackgroundImage') {
    return setSlideBackground(ast, command);
  }
  if (command.kind === 'presentation.setSlideTransition') return setSlideTransition(ast, command);
  if (command.kind === 'presentation.applySlideTransition') return applyPptxAstSlideTransition(ast, command);
  if (command.kind === 'presentation.setShowProperties') return setShowProperties(ast, command);
  if (command.kind === 'presentation.setSlideSize') return setSlideSize(ast, command);
  if (command.kind === 'presentation.setShapeText') return setShapeText(ast, command, entries);
  if (command.kind === 'presentation.setShapeAction') return setShapeAction(ast, command);
  if (command.kind === 'presentation.setShapeAltText') return setShapeAltText(ast, command);
  if (command.kind === 'presentation.setObject3d') return setObject3d(ast, command);
  if (diagramEditCommands.has(command.kind)) return setDiagram(ast, command, entries);
  if (command.kind === 'presentation.convertListToDiagram' || command.kind === 'presentation.convertPicturesToDiagram') {
    return createPptxAstDiagram(ast, command, entries);
  }
  if (command.kind === 'presentation.splitDiagramShapes') return splitDiagram(ast, command, entries);
  if (isPptxShapeGeometryEdit(command.kind)) return setShapeGeometry(ast, command);
  if (command.kind === 'presentation.restoreImageSize') {
    const { element } = shapeContext(ast, command.slideId, command.shapeId);
    if (element.type !== 'image' || !element.naturalSize) throw new Error('PPTX image has no available original size');
    const { x, y, width, height } = element.bounds;
    const size = element.naturalSize;
    // DrawingML rotates about the frame centre. Keeping its top-left corner
    // would shift an already positioned, rotated picture as its size changes.
    return setShapeTransform(ast, { ...command, kind: 'presentation.setShapeTransform',
      bounds: { ...size, x: Math.round(x + (width-size.width)/2), y: Math.round(y + (height-size.height)/2) } });
  }
  if (command.kind === 'presentation.setDrawingExtension') return setDrawingExtension(ast, command);
  if (command.kind === 'presentation.setSlideMetadata') {
    const target=shapeContext(ast,command.slideId,command.shapeId);
    if(target.element.locks?.noSelect) throw new Error('PPTX shape is locked');
    const designMetadata=setDrawingDesign(target.element.designMetadata,command);
    if(!designMetadata) return noChange(ast);
    const replace=(element: PresentationDrawing)=>Object.freeze({...element,designMetadata});
    const directElements=target.slide.directElements&&updateElement(target.slide.directElements,target.element.id,replace);
    const elements=updateElement(target.slide.elements,target.element.id,element=>Object.freeze({
      ...replace(element),meta:dirtyNodeMeta(element.meta),
    }));
    const slides=replaceSlide(ast.presentation.slides,target.slideIndex,{...target.slide,directElements,elements});
    return rootChange(ast,{nodeId:target.nodeId,dirtyFields:['designMetadata'],
      structuralChange:{kind:'property',nodeId:target.nodeId,property:'designMetadata',before:target.element.designMetadata,after:designMetadata},
      inverse:{kind:'pptx.internal.restore',commandKind:command.kind},presentation:{...ast.presentation,slides}});
  }
  if (command.kind === 'presentation.setShapeStyle') return setShapeStyle(ast, command);
  if (command.kind === 'presentation.setPictureEffect' || command.kind === 'presentation.setShapeEffect') {
    return setDrawingEffect(ast, command);
  }
  if (command.kind === 'presentation.setTableCellText' || command.kind === 'presentation.setTableCellCharacters') return setTableCellText(ast, command, entries);
  if (command.kind === 'presentation.setTableCellStyle') return setTableCellStyle(ast, command);
  if (command.kind === 'presentation.setTableCellPaint' || command.kind === 'presentation.clearTableDirectStyle') return setTablePaint(ast, command);
  if (command.kind === 'presentation.setTableStyle') return setTableStyle(ast, command);
  if (['presentation.setTableRowHeight', 'presentation.setTableColumnWidth'].includes(command.kind ?? '')) {
    return setTableDimension(ast, command);
  }
  if (command.kind === 'presentation.setTableTrackSizes') return setTableTrackSizes(ast, command);
  if (command.kind === 'presentation.setEmbeddedWorkbookCells') return setEmbeddedWorkbookCells(ast, command);
  if (command.kind === 'presentation.setChartExtension') {
    const target = shapeContext(ast, command.slideId, command.shapeId);
    if (!editableSeriesChart(target.element)) throw new TypeError('Expected a chart with editable native extensions');
    const update = editChartExtension(target.element, readChartExtension(command));
    if (!update) return noChange(ast);
    const result = updateChartDrawing(ast, target, update.drawing, update.edit, 'chartFields', {
      kind:'pptx.internal.restore', commandKind:command.kind,
    });
    return Object.freeze({ ...result, reportChangedParts:true });
  }
  if (command.kind === 'presentation.addChart') return addPptxAstChart(ast, command);
  if (command.kind === 'presentation.setChartSeriesSource' || command.kind === 'presentation.addChartSeries') {
    const target = shapeContext(ast, command.slideId, command.shapeId);
    if (!editableSeriesChart(target.element)) throw new Error('PPTX chart series cannot be edited');
    const update = editPptxAstChartSeries(target.element, readChartSource(command), ast.presentation.chartTrackingRefBased===true);
    if (!update) return noChange(ast);
    const property = command.kind === 'presentation.setChartSeriesSource' ? 'chartSeriesSource' : 'chartSeries';
    const result = updateChartDrawing(ast, target, update.drawing, update.edit, property, {
      kind: 'pptx.internal.restore', commandKind: command.kind,
    });
    return Object.freeze({ ...result, reportChangedParts: true });
  }
  if (isPptxChartAppearanceCommand(command.kind)) {
    const target = shapeContext(ast, command.slideId, command.shapeId);
    if (!editableSeriesChart(target.element)) throw new TypeError('Expected a native PPTX chart');
    const update = editPptxAstChartAppearance(target.element, readChartAppearance(command),
      command.kind === 'presentation.setChartElementFill' ? pptxTableThemeColors(target.slide.theme) : undefined);
    if (!update) return noChange(ast);
    const result = updateChartDrawing(ast, target, update.drawing, update.edit, 'chartAppearance', {
      kind: 'pptx.internal.restore', commandKind: command.kind,
    });
    return Object.freeze({ ...result, reportChangedParts: true });
  }
  if (command.kind === 'presentation.setNotesText') return setNotesText(ast, command);
  return undefined;
}

function setSlideVisibility(ast: PresentationSnapshot, command: PresentationEdit) {
  const masterVisibility = command.kind === 'presentation.setSlideMasterShapes';
  const property = masterVisibility ? 'showMasterShapes' : 'hidden';
  const value = command[property];
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  if (typeof value !== 'boolean') throw new TypeError(property + ' must be a boolean');
  const previous = itemAt(ast.presentation.slides, slideIndex);
  if (previous[property] === value) {
    return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
  }
  const inheritedElements = masterVisibility ? inheritedPptxSlideElements(
    ast.presentation.layouts.find((layout: Record<string, unknown>) => layout.partPath === previous.layout?.partPath),
    ast.presentation.masters.find((master: Record<string, unknown>) => master.partPath === previous.master?.partPath), value,
  ) : previous.inheritedElements;
  const nodeId = `pptx:slide:${previous.id}`;
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({
    ...previous,
    [property]: value, inheritedElements,
    meta: dirtyNodeMeta(previous.meta),
  });
  const dirtyNodeIds = addDirtyNode(ast.dirtyNodeIds, nodeId);
  const rootMeta = dirtyNodeMeta(ast.meta);
  const next = Object.freeze({
    ...ast,
    meta: rootMeta,
    presentation: Object.freeze({
      ...ast.presentation,
      meta: rootMeta,
      slides: Object.freeze(slides),
    }),
    dirtyNodeIds,
    dirtyFields: addDirtyFields(ast.dirtyFields, nodeId, [property]),
  });
  return Object.freeze({
    ast: next,
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property',
      nodeId,
      property,
      before: previous[property],
      after: value,
    })]),
    inverse: Object.freeze({
      kind: command.kind,
      slideId: previous.id,
      [property]: previous[property],
    }),
  });
}

function replaceText(ast: PresentationSnapshot, command: PresentationEdit) {
  if (typeof command.search !== 'string' || !command.search) throw new TypeError('search must be non-empty text');
  if (typeof command.replacement !== 'string') throw new TypeError('replacement must be text');
  const {search, replacement} = command;
  const selected = ast.presentation.slides.filter((slide: PresentationSlide) => command.slideId === undefined || slide.id === command.slideId);
  if (command.slideId !== undefined && !selected.length) throw new Error('PPTX slide was not found: ' + command.slideId);
  const exact = command.kind === 'presentation.replaceTextMatch';
  const noteMatch = exact && command.target === 'notes';
  const targets = command.targets ?? (noteMatch ? ['notes'] : ['shape', 'cell']);
  if (!isList(targets) || !targets.length || targets.some(item => !['shape', 'cell', 'notes'].includes(item))
      || exact && command.targets !== undefined || command.target !== undefined &&
        (!exact || command.target !== (noteMatch ? 'notes' : command.cellId === undefined ? 'shape' : 'cell'))) {
    throw new TypeError('Invalid PPTX replacement targets');
  }
  if (exact && (typeof command.slideId !== 'string' || (!noteMatch && typeof command.shapeId !== 'string')
    || typeof command.offset !== 'number' || !Number.isSafeInteger(command.offset) || command.offset < 0 || typeof command.length !== 'number' || !Number.isSafeInteger(command.length) || command.length <= 0
    || (noteMatch ? Boolean(command.shapeId) || command.cellId !== undefined : command.cellId === undefined ? typeof command.paragraph !== 'number' || !Number.isSafeInteger(command.paragraph) || command.paragraph < 0 : typeof command.cellId !== 'string'))) {
    throw new TypeError('The selected PPTX match has an invalid address');
  }
  let next = ast;
  let remaining = exact || command.all === false ? 1 : Number.POSITIVE_INFINITY;
  const changes: MutationResult[] = [];
  function cellMatch(paragraphs?: readonly {text: string}[]) {
    let offset = command.offset;
    if (offset === undefined || command.length === undefined) return;
    for (const [paragraph, item] of (paragraphs ?? []).entries()) {
      if (offset < item.text.length) return { paragraph, offset, length: command.length };
      offset -= item.text.length + 1;
      if (offset < 0) break;
    }
    return undefined;
  }
  const { paragraph, offset, length } = command;
  const shapeMatch = paragraph !== undefined && offset !== undefined && length !== undefined
    ? { paragraph, offset, length } : undefined;
  function revise(body: {paragraphs: Parameters<typeof replacePptxParagraphText>[0]} | undefined) {
    const match = exact ? command.cellId === undefined && !noteMatch ? shapeMatch : cellMatch(body?.paragraphs) : undefined;
    if (exact && !match) return undefined;
    const edit = replacePptxParagraphText(body?.paragraphs, search, replacement, command.matchCase === true, remaining, match);
    remaining -= edit.count;
    return edit.changed ? edit.paragraphs : undefined;
  }
  function reviseSlide(slide: PresentationSlide) {
    for (const shape of editableTextElements(slide.elements)) {
      if (!remaining || exact && shape.id !== command.shapeId) continue;
      const body = !targets.includes('shape') || exact && command.cellId !== undefined ? undefined : revise(shape.textBody);
      if (body && shape.textBody) {
        const target = shapeContext(next, slide.id, shape.id);
        const text = body.map(paragraph => paragraph.text).join('\n');
        const elements = updateElement(target.slide.elements, shape.id, element => Object.freeze({
          ...element, text, textBody: Object.freeze({ ...element.textBody, text, paragraphs: body }), meta: dirtyNodeMeta(element.meta),
        }));
        const result = rootChange(next, {
          nodeId: target.nodeId, dirtyFields: ['textCharacters'],
          structuralChange: { kind: 'replace', nodeId: target.nodeId, field: 'textBody' },
          inverse: { kind: 'presentation.setShapeText', slideId: slide.id, shapeId: shape.id, paragraphs: shape.textBody.paragraphs },
          presentation: { ...next.presentation, slides: replaceSlide(next.presentation.slides, target.slideIndex, { ...target.slide, elements }) },
        });
        next = result.ast;
        changes.push(result);
      }
      if (!targets.includes('cell')) continue;
      for (const row of shape.rows ?? []) for (const cell of row.cells) {
        if (!remaining || cell.horizontalMerge || cell.verticalMerge || exact && cell.id !== command.cellId) continue;
        const paragraphs = revise(cell.textBody);
        if (!paragraphs) continue;
        const target = shapeContext(next, slide.id, shape.id);
        const result = updateTableCellText(next, target, cell, paragraphs, 'presentation.setTableCellCharacters');
        next = result.ast;
        changes.push(result);
      }
    }
    if (!remaining || !targets.includes('notes') || !slide.notes?.text) return;
    const paragraphs = revise({ paragraphs: slide.notes.paragraphs ?? notesParagraphs(slide.notes) });
    if (!paragraphs) return;
    const result = setNotesText(next, { kind: 'presentation.setNotesText', slideId: slide.id, paragraphs }, true);
    next = result.ast;
    changes.push(result);
  }
  for (const slide of selected) reviseSlide(slide);
  if (exact && remaining) throw new Error('所选匹配已更改或无法替换，请重新查找。');
  if (!changes.length) return noChange(ast);
  return Object.freeze({
    ast: next,
    changed: true,
    changedNodeIds: Object.freeze([...new Set(changes.flatMap(change => change.changedNodeIds ?? []))]),
    structuralChanges: Object.freeze(changes.flatMap(change => change.structuralChanges ?? [])),
    inverse: Object.freeze({ kind: 'document.batch', commands: Object.freeze(changes.map(change => {
      if (!change.inverse) throw new Error('Missing PPTX text replacement inverse');
      return change.inverse;
    }).reverse()) }),
  });
}

function dirtyNodeMeta(meta: ReturnType<typeof createNodeMeta> | undefined) {
  if (!meta) throw new Error('Missing PPTX node metadata');
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function setSlideSize(ast: PresentationSnapshot, command: PresentationEdit) {
  if (typeof command.width !== 'number' || !Number.isSafeInteger(command.width) || command.width <= 0) throw new TypeError('width must be a positive safe integer');
  if (typeof command.height !== 'number' || !Number.isSafeInteger(command.height) || command.height <= 0) throw new TypeError('height must be a positive safe integer');
  const mode = command.mode ?? 'paper';
  if (mode !== 'paper' && mode !== 'fit' && mode !== 'cover') throw new TypeError('Unknown PPTX slide resize mode');
  if ([command.width,command.height].some(size => size < 914_400 || size > 51_206_400)) {
    throw new RangeError('PPTX slide dimensions must be between 1 and 56 inches');
  }
  const type = command.type ?? ast.presentation.slideSizeType;
  if (type !== undefined && !SLIDE_SIZE_TYPES.has(type)) throw new TypeError('Invalid PPTX slide size type');
  const previous = ast.presentation.slideSize;
  if (previous.width === command.width && previous.height === command.height && ast.presentation.slideSizeType === type) {
    return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
  }
  const resized = mode === 'paper' ? undefined : resizePptxFrames(ast.presentation, {width:command.width, height:command.height}, mode);
  const result = rootChange(ast, {
    nodeId: 'pptx:presentation:slide-size',
    dirtyFields: resized ? ['frames'] : [],
    structuralChange: {
      kind: 'property',
      nodeId: 'pptx:presentation',
      property: 'slideSize', mode,
      ...(resized ? { scale: resized.ratio, offset: { x: resized.dx, y: resized.dy }, parts: resized.parts } : {}),
      before: previous,
      after: { width: command.width, height: command.height },
    },
    inverse: resized ? { kind: 'pptx.internal.restore', commandKind: command.kind } : {
      kind: 'presentation.setSlideSize',
      width: previous.width,
      height: previous.height,
      type: ast.presentation.slideSizeType,
    },
    presentation: {
      ...ast.presentation,
      ...resized?.projection,
      slideSize: Object.freeze({ width: command.width, height: command.height }),
      slideSizeType: type,
    },
  });
  return !resized ? result : Object.freeze({ ...result, reportChangedParts: true,
    changedParts: Object.freeze([ast.presentation.partPath, ...resized.parts]) });
}

function setShapeText(ast: PresentationSnapshot, command: PresentationEdit, entries: OoxmlArchiveEntries) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  if (!command.paragraphSlice && (!isList(command.paragraphs) || !command.paragraphs.length)) {
    throw new TypeError('PPTX paragraphs must be a non-empty array');
  }
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const existing = findElement(slide.elements, command.shapeId);
  if (!existing) throw new Error(`PPTX shape was not found: ${command.shapeId}`);
  if (existing.locks?.noTextEdit === true) {
    throw new Error(`PPTX text editing is locked for shape ${existing.id} (noTextEdit)`);
  }
  if (existing.textBody?.paragraphs.some((paragraph) => paragraph.runs.some((run) => run.math))) {
    throw new Error('Use the native equation editor to change formulas in a text box');
  }
  if (!['shape', 'connector'].includes(existing.type) && !existing.textBody) {
    throw new Error('PPTX object cannot contain editable drawing text');
  }
  return replaceDrawingText(ast, slide, command, entries);
}

function relativeJump(value: string): value is keyof typeof PPTX_RELATIVE_SHAPE_ACTIONS {
  return Object.hasOwn(PPTX_RELATIVE_SHAPE_ACTIONS, value);
}

function setShapeAction(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  if (command.event !== undefined && !['click', 'hover'].includes(command.event)) throw new TypeError('Invalid PPTX shape event');
  const field = command.event === 'hover' ? 'hoverAction' : 'clickAction';
  const previous = target.element[field];
  const action = command.action;
  let value: ShapeAction | undefined;
  if (action !== null) {
    if (!action || typeof action !== 'object' || isList(action)) throw new TypeError('PPTX shape action must be an object or null');
    const { targetFrame, invalidUrl, sound, tooltip } = previous ?? {};
    value = {
      ...PPTX_DRAWING_ACTION_DEFAULTS,
      ...(previous ? { history: previous.history, highlightClick: previous.highlightClick, endSound: previous.endSound } : {}),
      ...(targetFrame !== undefined ? { targetFrame } : {}),
      ...(invalidUrl !== undefined ? { invalidUrl } : {}),
      ...(sound ? { sound } : {}),
      ...(tooltip !== undefined ? { tooltip } : {}),
      kind: action.kind === 'external' || action.kind === 'slide' || action.kind === 'relative' ? action.kind : 'native',
    };
    if (action.kind === 'external') {
      if (typeof action.target !== 'string' || !action.target.trim()) throw new TypeError('PPTX shape action target is required');
      validateSafePptxHyperlinkTarget(action.target);
      value.target = action.target;
    } else if (action.kind === 'file') {
      value.kind = 'native';
      value.rawAction = 'ppaction://hlinkfile';
      value.relationshipTarget = localPptxFileAction(action.target);
    } else if (action.kind === 'slide') {
      const slide = ast.presentation.slides.find(({ id }: { id: string }) => id === action.targetSlideId);
      if (!slide) throw new Error(`PPTX slide was not found: ${action.targetSlideId}`);
      value.target = slide.partPath;
      value.targetSlideId = slide.id;
      value.rawAction = 'ppaction://hlinksldjump';
    } else if (action.kind === 'media') {
      if (field !== 'clickAction' || !['audio', 'video'].includes(target.element.type)) {
        throw new TypeError('PPTX media click actions require an audio or video object');
      }
      // Preserve the parser's native action representation. The media
      // relationship belongs to the picture, never to this hyperlink.
      value.kind = 'native';
      value.rawAction = 'ppaction://media';
    } else if (action.kind === 'relative') {
      if (!action.jump || !relativeJump(action.jump)) throw new TypeError('Invalid PPTX relative shape action');
      value.jump = action.jump;
      value.rawAction = `ppaction://hlinkshowjump?jump=${PPTX_RELATIVE_SHAPE_ACTIONS[action.jump]}`;
    } else throw new TypeError('Unsupported PPTX shape action kind');
    const setting = value.rawAction && readPptxActionSetting(value.rawAction);
    if (setting) value.actionSetting = setting;
    if (action.soundResourceId === null) delete value.sound;
    else if (action.soundResourceId !== undefined) {
      // Reuse only a WAV cue already bound to this slide by the reader.
      // The caller cannot introduce an arbitrary OPC relationship.
      const cue = target.slide.elements.flatMap((e)=>[e.clickAction?.sound,e.hoverAction?.sound])
        .find(s=>s?.resourceId && s.resourceId===action.soundResourceId && s.relationshipId);
      if (!cue) throw new TypeError('The selected sound is unavailable on this slide');
      value.sound = cue;
    }
    if (action.tooltip === null) delete value.tooltip;
    else if (action.tooltip !== undefined) {
      if (typeof action.tooltip !== 'string' || action.tooltip.length > 255) throw new TypeError('Invalid PPTX action tooltip');
      value.tooltip = action.tooltip;
    }
    if (previous && previous.kind === value.kind && previous.target === value.target && previous.relationshipTarget === value.relationshipTarget
      && previous.rawAction === value.rawAction && previous.relationshipId) {
      value.relationshipId = previous.relationshipId;
      if (previous.relationshipType !== undefined) value.relationshipType = previous.relationshipType;
      if (previous.relationshipTargetMode !== undefined) value.relationshipTargetMode = previous.relationshipTargetMode;
    }
    Object.freeze(value);
  }
  if (!previous && !value || previous && value && (['kind', 'target', 'jump', 'tooltip', 'rawAction', 'relationshipTarget', 'sound'] as const).every(key => previous[key] === value[key])) return noChange(ast);
  const previousSlide = ast.presentation.slides.find((slide: PresentationSlide) => slide.partPath === previous?.target);
  return changeShapeProperties(ast, target, { [field]: value }, {
    ...command,
    action: previous ? omitUndefined({ ...previous, kind: previous.actionSetting?.kind === 'media' ? 'media' : previous.kind,
      targetSlideId: previousSlide?.id }) : null,
  });
}

function setShapeAltText(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  const patch: ShapePropertyPatch = {};
  const inverse = { ...command };
  for (const field of ['title', 'description'] as const) {
    if (!(field in command)) continue;
    const value = command[field];
    if (value !== null && (typeof value !== 'string' || /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/u.test(value))) {
      throw new TypeError(`PPTX ${field} must be valid text or null`);
    }
    if ((value ?? undefined) === target.element[field]) continue;
    patch[field] = value ?? undefined;
    inverse[field] = target.element[field] ?? null;
  }
  return Object.keys(patch).length ? changeShapeProperties(ast, target, patch, inverse) : noChange(ast);
}

// The patch must carry clears as own keys until the edited shape is created.
type ShapePropertyPatch = { [K in 'clickAction' | 'hoverAction' | 'title' | 'description']?: PresentationDrawing[K] | undefined };
function changeShapeProperties(ast: PresentationSnapshot, target: ShapeTarget, patch: ShapePropertyPatch, inverse: PresentationEdit) {
  const fields = Object.keys(patch);
  const elements = updateElement(target.slide.elements, target.element.id, element => Object.freeze(omitUndefined({
    ...element, ...patch, meta: dirtyNodeMeta(element.meta),
  })));
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, { ...target.slide, elements });
  return rootChange(ast, {
    nodeId: target.nodeId, dirtyFields: fields,
    structuralChange: { kind: 'property', nodeId: target.nodeId, fields, after: patch },
    inverse, presentation: { ...ast.presentation, slides },
  });
}

function setDiagram(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  if (target.element.type !== 'diagram') throw new Error('Selected object is not a native PPTX diagram');
  const next = editPptxDiagramAst(ast, target.slide, target.element, command, sourceEntries);
  if (!next) return noChange(ast);
  const {resources,...patch}=next;
  if (resources) ast={...ast,...resources};
  const elements = updateElement(target.slide.elements, target.element.id, element => Object.freeze({
    ...element, ...patch, meta: dirtyNodeMeta(element.meta),
  }));
  const directElements = target.slide.directElements && updateElement(target.slide.directElements, target.element.id,
    element => Object.freeze({ ...element, ...patch }));
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, { ...target.slide, elements, directElements });
  const result = rootChange(ast, {
    nodeId: target.nodeId, dirtyFields: ['diagramMarkup'],
    structuralChange: { kind: 'property', nodeId: target.nodeId, property: 'diagram', partSlots: patch.diagramChangedSlots },
    inverse: { kind: 'pptx.internal.restore', commandKind: command.kind },
    presentation: { ...ast.presentation, slides },
  });
  return Object.freeze({ ...result, reportChangedParts: true });
}

function splitDiagram(ast: PresentationSnapshot, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  if (target.element.type !== 'diagram') throw new Error('Selected object is not a native PPTX diagram');
  const { group, nodeIds, textBoxes, edit } = splitPptxDiagramAst(ast, target.slide, target.element, sourceEntries, command.target);
  const elements = updateElement(target.slide.elements, group.id, () => group);
  const directElements = target.slide.directElements && updateElement(target.slide.directElements, group.id, () => group);
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, { ...target.slide, elements, directElements });
  const result = rootChange(ast, {
    nodeId: target.nodeId,
    structuralChange: { kind: 'replace', nodeId: target.nodeId, property: 'drawingType', after: group.type },
    inverse: { kind: 'pptx.internal.restore', commandKind: command.kind },
    presentation: { ...ast.presentation, slides },
  });
  const text = ast.textBodiesBySlide[target.slide.id];
  return Object.freeze({ ...result, changedNodeIds: Object.freeze(nodeIds), reportChangedParts: true,
    ast: Object.freeze({ ...result.ast,
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, edit]),
      textBodiesBySlide: Object.freeze({ ...ast.textBodiesBySlide, [target.slide.id]: Object.freeze({
        ...text, sourcePart: text?.sourcePart ?? target.slide.partPath, boxes: Object.freeze({ ...text?.boxes, ...textBoxes }),
      }) }),
    }),
  });
}

function retainedModelBranch(ast: PresentationSnapshot, slide: PresentationSlide, shapeId: string) {
  if (!slide.models3d?.some((model: Record<string, unknown>) => model.drawingId === shapeId && model.pairedDrawing)) return;
  return retainedDrawingOwner(ast, slide, [shapeId], true);
}

function setObject3d(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  if (command.aspect === 'modelCamera') {
    const { slide, element, nodeId } = target;
    if (element.locks?.noSelect || element.locks?.noRot) throw new Error('PPTX model camera is locked');
    const models = slide.models3d ?? [];
    const paired = models.filter((model: Record<string, unknown>) => model.drawingId === element.id && model.pairedDrawing);
    if (paired.length !== 1 || element.type !== 'image') throw new Error('Missing or ambiguous PPTX model frame');
    const source = paired[0];
    if (!source) throw new Error("Missing PPTX model frame");
    const updated = withModelFieldOfView(source, command.settings ?? {});
    if (updated === source) return noChange(ast);
    const branch = retainedModelBranch(ast, slide, element.id);
    if (branch && !branch.camera)
      throw new Error('PPTX 保留扩展的模型镜头位置不唯一，无法安全调整视野。');
    const models3d = Object.freeze(models.map(model => model === source ? updated : model));
    const slides = replaceSlide(ast.presentation.slides, target.slideIndex, { ...slide, models3d, meta:dirtyNodeMeta(slide.meta) });
    const result = rootChange(ast, {
      nodeId, dirtyFields:['modelCamera'],
      structuralChange: { kind:'property', nodeId, property:'modelCamera',
        before:source.display?.camera, after:updated.display?.camera },
      inverse: { kind:'pptx.internal.restore', commandKind:command.kind },
      presentation: { ...ast.presentation, slides },
    });
    return Object.freeze({ ...result, reportChangedParts:true });
  }
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  const patch = editPptxDrawing3d(target.element, profile, target.slide.theme, readDrawing3d(command));
  if (!patch) return noChange(ast);
  const replace = (element: PresentationDrawing) => Object.freeze(omitUndefined({ ...element, ...patch }));
  const directElements = target.slide.directElements && updateElement(target.slide.directElements, target.element.id, replace);
  const elements = updateElement(target.slide.elements, target.element.id, element => Object.freeze({
    ...replace(element), meta: dirtyNodeMeta(element.meta),
  }));
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, { ...target.slide, elements, directElements });
  const result = rootChange(ast, {
    nodeId: target.nodeId, dirtyFields: ['drawing3dMarkup'],
    structuralChange: { kind: 'property', nodeId: target.nodeId, property: 'appearance3d',
      before: target.element.appearance3d, after: patch.appearance3d },
    inverse: { kind: 'pptx.internal.restore', commandKind: command.kind },
    presentation: { ...ast.presentation, slides },
  });
  return Object.freeze({ ...result, reportChangedParts: true });
}

function setDrawingExtension(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  let models3d=target.slide.models3d;
  let result: ReturnType<typeof extensionChange> | {
    summary: {kind:'animPr'; host:'embedAnim'}; patch: Pick<DrawingPatch, 'drawingExtensionChanges'>; partPath?: string;
  };
  if (command.extension==='animPr' && command.operation==='remove' && (command.host??'embedAnim')==='embedAnim') {
    const candidates=models3d?.filter((item: Record<string, unknown>)=>item.drawingId===target.element.id && item.pairedDrawing && item.embeddedAnimation);
    if (!models3d || candidates?.length!==1 || target.element.locks?.noSelect) throw new Error('PPTX model animation is unavailable');
    models3d=Object.freeze(models3d.map(item=>{
      if(item!==candidates[0]) return item;
      const { embeddedAnimation:_old,...rest }=item;
      return Object.freeze(rest);
    }));
    const summary=Object.freeze({kind:'animPr',host:'embedAnim'});
    result={summary,patch:{drawingExtensionChanges:Object.freeze([...(target.element.drawingExtensionChanges??[]),
      Object.freeze({summary,operation:'remove' as const})])}};
  } else result=extensionChange(target.element,command,ast.dirtyFields[target.nodeId] ?? []);
  if (!result) return noChange(ast);
  const { patch,summary,partPath } = result;
  if (partPath) {
    const links=ast.source.relationshipSets.flatMap((owner)=>owner.relationships)
      .filter((link)=>link.resolvedTarget===partPath&&link.targetMode==='Internal');
    const hosts: PresentationDrawing[]=[];
    function visit(elements: readonly PresentationDrawing[]) {
      for (const element of elements) {
        if (element.partPath===partPath||element.userShapes?.partPath===partPath) hosts.push(element);
        if (element.children)visit(element.children);
      }
    }
    for(const page of ast.presentation.slides)visit(page.elements);
    if(links.length!==1||hosts.length!==1) throw new Error('Shared PPTX drawing content requires a separate copy');
  }
  const replace = (element: PresentationDrawing) => Object.freeze(omitUndefined({ ...element, ...patch }));
  const directElements = target.slide.directElements && updateElement(target.slide.directElements,target.element.id,replace);
  const elements = updateElement(target.slide.elements,target.element.id,element=>Object.freeze({
    ...replace(element),meta:dirtyNodeMeta(element.meta),
  }));
  let legacy = target.slide.legacy;
  if (summary.kind === 'compatExt' && legacy) {
    const references = legacy.references.filter((item: Record<string, unknown>)=>item.drawingId!==target.element.id || item.legacyShapeId!==summary.attributes.spid);
    const key = summary.attributes.spid?.replace(/^_x0000_s(?=\d+$)/iu,'');
    const preview = references.some((item: Record<string, unknown>)=>item.legacyShapeId===summary.attributes.spid) ? legacy.preview :
      Object.freeze(legacy.preview.filter((item: Record<string, unknown>)=>item.id!=='legacy:drawing:'+key));
    legacy = Object.freeze({ ...legacy,references:Object.freeze(references),preview });
  }
  const slides = replaceSlide(ast.presentation.slides,target.slideIndex,omitUndefined({ ...target.slide,elements,directElements,legacy,models3d }));
  const changed = rootChange(ast,{
    nodeId:target.nodeId, dirtyFields:['drawingExtensions'],
    structuralChange:{ kind:'property',nodeId:target.nodeId,property:summary.kind,before:summary,after:command.operation },
    inverse:{ kind:'pptx.internal.restore',commandKind:command.kind },
    presentation:{ ...ast.presentation,slides },
  });
  return partPath ? Object.freeze({...changed,reportChangedParts:true,changedParts:Object.freeze([partPath])}) : changed;
}

function setShapeMetadata(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  let field: string;
  type Metadata = string | boolean | NonNullable<PresentationDrawing['locks']>;
  let value: Metadata;
  let previous: Metadata | undefined;
  if (command.kind === 'presentation.setShapeHidden') {
    if (typeof command.hidden !== 'boolean') throw new TypeError('hidden must be a boolean');
    field = 'hidden'; value = command.hidden; previous = target.element.hidden === true;
  } else if (command.kind === 'presentation.setShapeDecorative') {
    if (typeof command.decorative !== 'boolean') throw new TypeError('decorative must be a boolean');
    field = 'decorative'; value = command.decorative; previous = target.element.decorative;
  } else if (command.kind === 'presentation.setShapeName') {
    if (typeof command.name !== 'string' || !command.name.trim()) throw new TypeError('shape name must be non-empty text');
    field = 'name'; value = command.name; previous = target.element.name;
  } else {
    if (!command.locks || typeof command.locks !== 'object' || isList(command.locks) || Object.keys(command.locks).length === 0) {
      throw new TypeError('PPTX locks must contain at least one property');
    }
    checkDrawingLocks(target.element.type, command.locks);
    field = 'locks'; previous = target.element.locks ?? Object.freeze({});
    value = Object.freeze({ ...previous, ...command.locks });
  }
  if (JSON.stringify(previous) === JSON.stringify(value)) return noChange(ast);
  const elements = updateElement(target.slide.elements, target.element.id, (element) => Object.freeze({
    ...element, [field]: value, meta: dirtyNodeMeta(element.meta),
  }));
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, { ...target.slide, elements });
  return rootChange(ast, {
    nodeId: target.nodeId,
    dirtyFields: [field],
    structuralChange: { kind: 'property', nodeId: target.nodeId, property: field, before: previous, after: value },
    inverse: field === 'decorative' && previous === undefined
      ? { kind: 'pptx.internal.restore', commandKind: command.kind }
      : { kind: command.kind, ...optionalField('slideId', command.slideId), ...optionalField('shapeId', command.shapeId), [field]: previous },
    presentation: { ...ast.presentation, slides },
  });
}

function setShapesHidden(ast: PresentationSnapshot, command: PresentationEdit) {
  if (!isList(command.shapeIds) || command.shapeIds.length === 0 || new Set(command.shapeIds).size !== command.shapeIds.length) {
    throw new TypeError('PPTX shapeIds must contain unique shape identities');
  }
  let next = ast;
  const changes: Extract<ReturnType<typeof setShapeMetadata>,{structuralChanges:readonly object[]}>[] = [];
  for (const shapeId of command.shapeIds) {
    const result = setShapeMetadata(next, { ...command, kind: 'presentation.setShapeHidden', shapeId });
    next = result.ast;
    if (result.changed && 'structuralChanges' in result) changes.push(result);
  }
  if (changes.length === 0) return noChange(ast);
  return Object.freeze({
    ast: next,
    changed: true,
    changedNodeIds: Object.freeze(changes.flatMap<string>(({ changedNodeIds }) => changedNodeIds)),
    structuralChanges: Object.freeze(changes.flatMap(({ structuralChanges }) => structuralChanges)),
    inverse: Object.freeze({ kind: 'document.batch', commands: Object.freeze(changes.map(({ inverse }) => inverse).reverse()) }),
  });
}

function setTableCellText(ast: PresentationSnapshot, command: PresentationEdit, entries: OoxmlArchiveEntries) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  if (!isPresentationTable(target.element)) throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const previous = findTableCell(target.element, command.cellId);
  if (!previous) throw new Error(`PPTX table cell was not found: ${command.cellId}`);
  if (command.kind === 'presentation.setTableCellCharacters') return setTableCellCharacters(ast, target, previous, command);
  if (!isList(command.paragraphs) || command.paragraphs.length === 0) {
    throw new TypeError('PPTX table cell paragraphs must be a non-empty array');
  }
  if (target.element.locks?.noSelect || target.element.locks?.noTextEdit || previous.horizontalMerge || previous.verticalMerge) {
    throw new Error('PPTX table cell text is not editable: ' + command.cellId);
  }
  if (previous.textBody?.paragraphs.some(p => p.runs.some(run => run.math))) {
    throw new Error('Use the native equation editor to change formulas in a table');
  }
  const prepared = planWholeText(ast, target.slide, command.paragraphs, entries);
  // Project the same typed syntax the compiler will write, keeping defaults out of the authored properties.
  const { slide } = target;
  const paragraphs = projectPptxLayoutMarkup(prepared.pending, slide, ast.textBodiesBySlide[slide.id],
    slide.theme, entries, (path: string) => path).text(prepared.syntax).paragraphs;
  if (JSON.stringify(previous.textBody?.paragraphs ?? []) === JSON.stringify(paragraphs)) return noChange(ast);
  const edit = { kind: command.kind, ...optionalField('slideId', command.slideId), ...optionalField('shapeId', command.shapeId), ...optionalField('cellId', command.cellId),
    paragraphs: freezeParagraphs(prepared.paragraphs), textLinks: prepared.links, ...optionalField('textPictureAssets', prepared.assets) };
  const update = updateTableCellText(prepared.pending, target, previous, paragraphs, command.kind, edit);
  return { ...update, textRelationshipsRemoved: paragraphsOwnRelationships(previous.textBody?.paragraphs ?? []),
    textRelationshipsAdded: paragraphsOwnRelationships(paragraphs) };
}

function setTableCellCharacters(ast: PresentationSnapshot, target: ReturnType<typeof shapeContext>, previous: PresentationCell, command: PresentationEdit) {
  if (target.element.locks?.noSelect || target.element.locks?.noTextEdit || previous.horizontalMerge || previous.verticalMerge) {
    throw new Error(`PPTX table cell text is not editable: ${command.cellId}`);
  }
  const { replacements } = command;
  if (!isList(replacements) || !replacements.length) throw new TypeError('PPTX text replacements must be an array');
  const paragraphs = [...(previous.textBody?.paragraphs ?? [])];
  const updated = new Set<string>();
  let changed = false;
  for (const { paragraphIndex, runIndex, expected, text } of replacements) {
    if (!Number.isSafeInteger(paragraphIndex) || paragraphIndex < 0 || !Number.isSafeInteger(runIndex) || runIndex < 0
      || typeof expected !== 'string' || typeof text !== 'string' || /[\r\n]/u.test(text)) throw new TypeError('Invalid PPTX character replacement');
    const paragraph = paragraphs[paragraphIndex];
    const index = paragraph?.runs.map((run, i) => run.math ? -1 : i).filter(i => i >= 0)[runIndex];
    if (!paragraph || index === undefined) throw new Error('PPTX character replacement requires an editable text run');
    const run = paragraph.runs[index];
    if (!run || run.break || run.fieldType || run.fieldId || run.field || run.hyperlink || run.href || run.action || run.clickAction || run.hoverAction) {
      throw new Error('PPTX character replacement requires an editable text run');
    }
    const key = `${paragraphIndex}:${runIndex}`;
    if (updated.has(key) || run.text !== expected) throw new Error('PPTX text run has changed');
    updated.add(key);
    if (expected === text) continue;
    const runs = [...paragraph.runs];
    runs[index] = Object.freeze({ ...run, text });
    paragraphs[paragraphIndex] = Object.freeze({ ...paragraph, runs: Object.freeze(runs), text: runs.map(run => run.text).join('') });
    changed = true;
  }
  return changed ? updateTableCellText(ast, target, previous, Object.freeze(paragraphs), command.kind, command) : noChange(ast);
}

function setTableCellTextRange(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  if (target.element.type !== 'table' || target.element.locks?.noTextEdit) {
    throw new TypeError(`PPTX table text is not editable: ${command.shapeId}`);
  }
  const previous = findTableCell(target.element, command.cellId);
  if (!previous || previous.horizontalMerge || previous.verticalMerge) throw new Error(`PPTX table cell was not found: ${command.cellId}`);
  const source = previous.textBody?.paragraphs ?? [];
  if (paragraphsOwnRelationships(source) || source.some(paragraph => paragraph.runs?.some(run =>
    run.math || run.break || run.field || run.fieldType || run.fieldId || run.href || run.action || run.clickAction || run.hoverAction))) {
    throw new Error('PPTX table cell contains protected text');
  }
  const paragraphs = projectPptxCellTextRange(ast, source, target.slide.theme, command);
  return paragraphs ? updateTableCellText(ast, target, previous, paragraphs, command.kind,
    { ...command, kind: 'writeTableCellTextRange', commandKind: command.kind }) : noChange(ast);
}

function updateTableCellText(ast: PresentationSnapshot, target: ReturnType<typeof shapeContext>, previous: PresentationCell, paragraphs: readonly PresentationParagraph[], kind: string, edit?: PresentationEdit) {
  const cellId = previous.id;
  if (!isPresentationTable(target.element)) throw new Error('PPTX cell has no table');
  const rows = Object.freeze(target.element.rows.map((row: PresentationRow) => Object.freeze({
    ...row,
    cells: Object.freeze(row.cells.map(cell => cell.id === cellId ? withTableCellText(cell, paragraphs) : cell)),
  })));
  const table = Object.freeze({ ...target.element, rows, meta: dirtyNodeMeta(target.element.meta) });
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, withPptxSlideTable(target.slide, table));
  const cellNodeId = `pptx:table-cell:${target.slide.id}:${target.element.id}:${cellId}`;
  const result = rootChange(ast, {
    nodeId: target.nodeId,
    dirtyFields: [`tableCell:${cellId}`],
    structuralChange: { kind: 'replace', nodeId: cellNodeId, field: 'textBody' },
    inverse: edit?.replacements ? { ...edit, replacements: edit.replacements.map(replacement => ({
      ...replacement, expected: replacement.text, text: replacement.expected,
    })) } : {
      kind: 'presentation.setTableCellText',
      slideId: target.slide.id, shapeId: target.element.id, cellId,
      paragraphs: previous.textBody?.paragraphs ?? [{ runs: [{ text: previous.text ?? '' }] }],
    },
    presentation: { ...ast.presentation, slides },
  });
  return appendTableEdit(result, edit ?? { kind, slideId: target.slide.id, shapeId: target.element.id, cellId, paragraphs });
}

const TABLE_CELL_STYLE_FIELDS = Object.freeze([
  'marginLeft', 'marginRight', 'marginTop', 'marginBottom',
  'verticalAlignment', 'textDirection', 'fill',
] as const);

function setTableCellStyle(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  if (!isPresentationTable(target.element)) throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const previous = findTableCell(target.element, command.cellId);
  if (!previous) throw new Error(`PPTX table cell was not found: ${command.cellId}`);
  const touched = TABLE_CELL_STYLE_FIELDS.filter((field) => command[field] !== undefined);
  if (touched.length === 0) throw new TypeError('PPTX table-cell style edit must contain at least one property');
  const replacement = { ...previous };
  const changedFields: typeof touched = [];
  for (const field of touched) {
    if (command[field] === null) delete replacement[field];
    else if (field === 'fill') {
      if (command.fill != null) replacement.fill = freezeStyleValue(command.fill);
      else delete replacement.fill;
    }
    else if (field === 'verticalAlignment' || field === 'textDirection') {
      const value = command[field];
      if (value != null) replacement[field] = value;
    }
    else replacement[field] = pptxTableMarginInEmu(command[field], field) / 12_700;
    if (JSON.stringify(replacement[field]) !== JSON.stringify(previous[field])) changedFields.push(field);
  }
  if (changedFields.length === 0) return noChange(ast);
  const rows = Object.freeze(target.element.rows.map(row => Object.freeze({
    ...row,
    cells: Object.freeze(row.cells.map((cell) => cell.id === command.cellId
      ? Object.freeze(replacement)
      : cell)),
  })));
  const table = Object.freeze({ ...target.element, rows, meta: dirtyNodeMeta(target.element.meta) });
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, withPptxSlideTable(target.slide, table));
  const cellNodeId = `pptx:table-cell:${target.slide.id}:${target.element.id}:${command.cellId}`;
  const result = rootChange(ast, {
    nodeId: target.nodeId,
    dirtyFields: [`tableCellStyle:${command.cellId}`],
    structuralChange: { kind: 'property', nodeId: cellNodeId, property: 'style' },
    inverse: {
      kind: 'presentation.setTableCellStyle',
      slideId: target.slide.id, shapeId: target.element.id, ...optionalField('cellId', command.cellId),
      ...Object.fromEntries(changedFields.map((field) => [field, previous[field] ?? null])),
    },
    presentation: { ...ast.presentation, slides },
  });
  return appendTableEdit(result, { kind: 'writeTableCellStyle', slideId: target.slide.id, shapeId: target.element.id,
    ...optionalField('cellId', command.cellId), ...Object.fromEntries(changedFields.map(field => [field, replacement[field] ?? null])),
  });
}

const TABLE_STYLE_FIELDS = Object.freeze([
  'styleId', 'firstRow', 'firstColumn', 'lastRow', 'lastColumn',
  'bandedRows', 'bandedColumns', 'rightToLeft',
] as const);

function setTablePaint(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  const { element } = target;
  if (!isPresentationTable(element)) throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const clear = command.kind === 'presentation.clearTableDirectStyle';
  let paint: TablePaint = {};
  let slots: Map<string,TableSlot> | undefined;
  if (clear && command.cellId !== undefined) {
    const cell = findTableCell(element, command.cellId);
    if (!cell) throw new Error('PPTX table cell was not found: ' + command.cellId);
    slots = new Map(pptxTablePaintRegion(element.rows.map(row => row.cells), cell.row, cell.column)
      .map(slot => [tableItem(tableItem(element.rows, slot.row).cells, slot.column).id, slot]));
  }
  let image: { fill: ShapePictureFill; asset?: PictureFillAsset } | undefined;
  if (!clear) {
    const cell = findTableCell(element, command.cellId);
    if (!cell) throw new Error(`PPTX table cell was not found: ${command.cellId}`);
    if (command.fill?.kind === 'image') {
      const key = [target.slide.id, element.id, cell.row, cell.column].join('-');
      image = stagePptxPictureFill(ast, target.slide, cell.fill?.kind === 'image' ? cell.fill : undefined, command.fill, {
        placement:normalizePictureFillPlacement(command.fill), partStem:'mokrew-table-' + key,
        relationshipStem:'rIdMokrewTable' + key + '-' + ast.tableEdits.length,
      });
    }
    paint = normalizePptxTablePaint(command, pptxTableThemeColors(target.slide.theme), image?.fill);
    slots = new Map(pptxTablePaintRegion(element.rows.map(row => row.cells), cell.row, cell.column, paint.border?.target,
      command.borderSegment === true, element.rightToLeft === true, paint.border?.range)
      .map(slot => [tableItem(tableItem(element.rows, slot.row).cells, slot.column).id, slot]));
  }
  const same = (prior: unknown, next: Record<string, unknown> | undefined) => prior === next || isObject(prior) && next && Object.keys(prior).length === Object.keys(next).length
    && Object.entries(prior).every(([key, value]) => next[key] === value);
  const dirtyCells: string[] = [];
  const cellPatches: TableCellPatch[] = [];
  const rows = element.rows.map(row => {
    const originalCount = dirtyCells.length;
    const cells = row.cells.map((cell) => {
      const slot = slots?.get(cell.id);
      if (clear && slots && !slot) return cell;
      const fill = clear ? null : slot ? paint.fill : undefined;
      const lines = { ...cell.borders };
      const borders: TableCellPatch['borders'] = {};
      for (const side of clear ? Object.keys(lines) : slot?.sides ?? []) {
        const line = clear ? null : paint.border?.line ?? null;
        if (same(line ?? undefined, lines[side])) continue;
        borders[side] = line;
        if (line === null) delete lines[side];
        else lines[side] = line;
      }
      const fillChanged = fill !== undefined && !same(fill ?? undefined, cell.fill);
      if (!fillChanged && same(lines, cell.borders ?? {})) return cell;
      dirtyCells.push(cell.id);
      cellPatches.push(Object.freeze({ row: cell.row, column: cell.column, borders: Object.freeze(borders),
        ...(fillChanged ? { fill } : {}),
      }));
      const updated = { ...cell };
      if (fillChanged) {
        if (fill) updated.fill = fill;
        else delete updated.fill;
      }
      if (Object.keys(lines).length) updated.borders = Object.freeze(lines);
      else delete updated.borders;
      return Object.freeze(updated);
    });
    return originalCount === dirtyCells.length ? row : Object.freeze({ ...row, cells: Object.freeze(cells) });
  });
  if (!dirtyCells.length) return noChange(ast);
  const next = Object.freeze({ ...element, rows: Object.freeze(rows), meta: dirtyNodeMeta(element.meta) });
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, withPptxSlideTable(target.slide, next));
  const path = image?.fill.partPath;
  const staged = image?.asset && path ? {
    ...ast, pictureFillAssets:Object.freeze({ ...ast.pictureFillAssets,[path]:image.asset }),
    resourcePaths:Object.freeze([...new Set([...ast.resourcePaths,path])].sort()),
    resourceMimeTypes:Object.freeze({ ...ast.resourceMimeTypes,[path]:image.asset.mimeType }),
  } : ast;
  const result = rootChange(staged, {
    nodeId: target.nodeId,
    dirtyFields: ['tablePaint'],
    structuralChange: { kind: 'property', nodeId: target.nodeId, property: 'tablePaint', cells: Object.freeze(dirtyCells) },
    inverse: { kind: 'pptx.internal.restore', commandKind: command.kind },
    presentation: { ...ast.presentation, slides },
  });
  return appendTableEdit(image ? { ...result, reportChangedParts:true } : result, { kind: 'writeTableCellPaint', slideId: target.slide.id, shapeId: element.id,
    cellPatches: Object.freeze(cellPatches), ...(image?.asset ? { imageAsset:image.asset } : {}),
  });
}

function setTableStyle(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  if (!isPresentationTable(target.element)) throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const touched = TABLE_STYLE_FIELDS.filter((field) => command[field] !== undefined);
  if (touched.length === 0) throw new TypeError('PPTX table style edit must contain at least one property');
  const replacement = { ...target.element };
  const changedFields: (typeof TABLE_STYLE_FIELDS)[number][] = [];
  for (const field of touched) {
    if (command[field] === null) delete replacement[field];
    else if (field === 'styleId') {
      if (command.styleId != null) replacement.styleId = command.styleId;
    } else {
      const value = command[field];
      if (value != null) replacement[field] = value;
    }
    if (field !== 'styleId' || replacement[field] !== target.element[field]) changedFields.push(field);
  }
  if (command.styleId != null && replacement.inlineTableStyle) {
    delete replacement.inlineTableStyle;
    if (!changedFields.includes('styleId')) changedFields.push('styleId');
  }
  if (changedFields.length === 0) return noChange(ast);
  replacement.meta = dirtyNodeMeta(target.element.meta);
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, withPptxSlideTable(target.slide, Object.freeze(replacement)));
  const result = rootChange(ast, {
    nodeId: target.nodeId,
    dirtyFields: ['tableStyle'],
    structuralChange: { kind: 'property', nodeId: target.nodeId, property: 'tableStyle' },
    inverse: target.element.inlineTableStyle && command.styleId != null
      ? { kind: 'pptx.internal.restore', commandKind: command.kind } : {
      kind: 'presentation.setTableStyle', slideId: target.slide.id, shapeId: target.element.id,
      ...Object.fromEntries(changedFields.map((field) => [field, target.element[field] ?? null])),
    },
    presentation: { ...ast.presentation, slides },
  });
  return appendTableEdit(result, { kind: 'writeTableStyle', slideId: target.slide.id, shapeId: target.element.id,
    ...Object.fromEntries(changedFields.map(field => [field, replacement[field] ?? null])),
  });
}

function setTableDimension(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  if (!isPresentationTable(target.element)) throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const rowEdit = command.kind === 'presentation.setTableRowHeight';
  const members = rowEdit ? target.element.rows : target.element.columns;
  const memberId = rowEdit ? command.rowId : command.columnId;
  const property = rowEdit ? 'height' : 'width';
  const value = command[property];
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value <= 0) throw new TypeError(`PPTX table ${property} must be a positive safe integer`);
  const memberIndex = members.findIndex(({ id }: { id: string }) => id === memberId);
  if (memberIndex < 0) throw new Error(`PPTX table ${rowEdit ? 'row' : 'column'} was not found: ${memberId}`);
  const previous = members[memberIndex];
  if (!previous) throw new Error('PPTX table member was not found: ' + memberId);
  const previousValue = 'height' in previous ? previous.height : previous.width;
  if (previousValue === value) return noChange(ast);
  const replacements = [...members];
  replacements[memberIndex] = Object.freeze({ ...previous, [property]: value });
  const table = Object.freeze({
    ...target.element,
    [rowEdit ? 'rows' : 'columns']: Object.freeze(replacements),
    meta: dirtyNodeMeta(target.element.meta),
  });
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, withPptxSlideTable(target.slide, table));
  const memberNodeId = `pptx:table-${rowEdit ? 'row' : 'column'}:${target.slide.id}:${target.element.id}:${memberId}`;
  const result = rootChange(ast, {
    nodeId: target.nodeId,
    dirtyFields: [`tableDimension:${memberId}`],
    structuralChange: {
      kind: 'property', nodeId: memberNodeId, property, before: previousValue, after: value,
    },
    inverse: Object.freeze({ ...command, [property]: previousValue }),
    presentation: { ...ast.presentation, slides },
  });
  return appendTableEdit(result, pptxTableGridDelta(target.slide.id, table));
}

function setTableTrackSizes(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  const source = target.element;
  if (!isPresentationTable(source)) throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  if (source.locks?.noResize) throw new Error('PPTX table resize is locked (noResize)');
  const inverse: PresentationEdit = { kind: command.kind, ...optionalField('slideId', command.slideId), ...optionalField('shapeId', command.shapeId) };
  const fields: string[] = [];
  const updates: { columns?: typeof source.columns; rows?: typeof source.rows } = {};
  for (const [collection, key, property] of [['columns', 'widths', 'width'], ['rows', 'heights', 'height']] as const) {
    if (command[key] === undefined) continue;
    const previous = collection === 'columns' ? source.columns.map(track => track.width) : source.rows.map(track => track.height);
    const next = validatePptxTableTrackSizes(command[key], previous.length);
    if (next.every((size, index) => size === previous[index])) continue;
    inverse[key] = Object.freeze(previous);
    fields.push(key);
    const resize = <T extends object>(track: T, index: number) =>
      next[index] === previous[index] ? track : Object.freeze({ ...track, [property]: next[index] });
    if (collection === 'columns') updates.columns = Object.freeze(source.columns.map(resize));
    else updates.rows = Object.freeze(source.rows.map(resize));
  }
  if (!fields.length) return noChange(ast);
  const table = Object.freeze({ ...source, ...updates, meta: dirtyNodeMeta(source.meta) });
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, withPptxSlideTable(target.slide, table));
  return appendTableEdit(rootChange(ast, {
    nodeId: target.nodeId, dirtyFields: fields,
    structuralChange: { kind: 'property', nodeId: target.nodeId, property: 'tableTrackSizes' },
    inverse: Object.freeze(inverse), presentation: { ...ast.presentation, slides },
  }), pptxTableGridDelta(target.slide.id, table));
}

function setEmbeddedWorkbookCells(ast: PresentationSnapshot, command: PresentationEdit) {
  const { element, slide, nodeId, slideIndex } = shapeContext(ast, command.slideId, command.shapeId);
  const { embeddedObject: object, workbookAst: book } = element;
  const chart = element.type === 'chart' && element.sourceWorkbook?.kind === 'embedded' && element.editableData;
  if (!book || book.signed || (!chart && !(element.type === 'embedded-object' && object && 'editableWorkbook' in object && object.editableWorkbook))
      || element.locks?.noSelect || !slide.elements.includes(element)) {
    throw new Error('No editable embedded workbook on this drawing');
  }
  const requestedChanges = command.changes ?? [];
  if (!isList(command.changes) || !command.changes.length || command.changes.length > 256)
    throw new RangeError('An embedded workbook edit requires 1 to 256 cells');
  const part = chart ? element.sourceWorkbook.partPath : object?.sourcePartPath;
  if (!part) throw new Error('Missing PPTX workbook source part');
  const uses = (elements: readonly PresentationDrawing[]) : number => elements.reduce((count, other) => count + Number(other.embeddedObject?.sourcePartPath === part
    || other.sourceWorkbook?.partPath === part) + (other.children ? uses(other.children) : 0), 0);
  const owners = ast.source.relationshipSets.flatMap((set) => set.relationships).filter((link) => link.resolvedTarget === part);
  if (command.dataScope !== undefined && (!chart || !['shared', 'selection'].includes(command.dataScope))) {
    throw new Error('Unsupported embedded workbook edit scope');
  }
  if (command.dataScope !== 'shared' && (owners.length > 1 || ast.presentation.slides.reduce((n, page) => n + uses(page.elements), 0) !== 1)) {
    throw new Error('Cannot update a workbook shared by several frames');
  }
  if (command.appendRows!==undefined) {
    if (command.appendRows!==true || !chart || !editableSeriesChart(element) || command.dataScope==='shared') throw new Error('Expected a local chart append');
    const updated = appendChartSourceRows(element,command.changes);
    checkWorkbookInputs(book,updated.changes);
    const edit=Object.freeze({kind:'presentation.setChartData',slideId:slide.id,shapeId:element.id,
      appendedRows:updated.changes,workbookPart:part});
    return updateChartDrawing(ast,{element,slide,nodeId,slideIndex},{workbookAst:updated.book},edit,'chartSource',
      Object.freeze({kind:'pptx.internal.restore',commandKind:command.kind}));
  }
  const values = pptxDictionary<string | number>();
  for (const { sheet, cell, expected, value } of requestedChanges) {
    const source = book.sheets.find((s: Record<string, unknown>) => s.name === sheet);
    const old = source?.cells[cell];
    if (typeof cell !== 'string' || !/^[A-Z]{1,3}[1-9]\d*$/u.test(cell) || !old || old.formula || source.protected
        || typeof old.value !== typeof value || !(typeof value === 'string'
          ? value.length <= 32767 && !/[\0-\x08\x0B\x0C\x0E-\x1F\uD800-\uDFFF\uFFFE\uFFFF]/u.test(value)
          : Number.isFinite(value))) throw new Error('The embedded data cell is not writable with this value');
    const key = sheet.toLowerCase() + '!' + cell;
    if (old.value !== expected || key in values) throw new Error('Stale or duplicate embedded workbook cell');
    values[key] = value;
  }
  if (chart) {
    if (!editableSeriesChart(element)) throw new Error('PPTX chart series cannot be edited');
    return setChartData(ast, { kind: 'presentation.setChartData', slideId: slide.id, shapeId: element.id,
      ...optionalField('dataScope', command.dataScope), ...pptxSeriesForWorkbookCells(element, values) });
  }
  const prior = ast.embeddedWorkbookEdits?.[part];
  const owner = slide.partPath;
  const links = ast.source.relationshipSets.find((set) => set.sourcePart === owner)?.relationships ?? [];
  const poster = object?.fallback;
  if (!object || !poster || !('pictureSources' in poster) || !poster.pictureSources?.embedded || !poster.resourceId) {
    throw new Error('The embedded workbook preview is unavailable');
  }
  const relation = links.find((r) => r.id === poster.relationshipId && r.resolvedTarget === (prior?.originalPreview ?? poster.resourceId));
  if (!relation || !links.some((r) => r.id === object.relationshipId && r.resolvedTarget === part))
    throw new Error('The embedded workbook owner changed');
  const child = editChartWorkbookAst(book, values);
  checkWorkbookInputs(book,child.changes);
  if (!child.changes.length) return noChange(ast);
  let preview = poster.resourceId;
  if (!prior) {
    const links = ast.source.relationshipSets.flatMap((set) => set.relationships);
    if (links.filter((r) => r.resolvedTarget === preview).length > 1) {
      const reserved = new Set([...ast.resourcePaths, ...ast.source.parts.map((p) => p.partPath), ...links.map((r) => r.resolvedTarget)]);
      const folder = posix.dirname(preview);
      for (let n = 1; reserved.has(preview); ++n) preview = posix.join(folder, 'embedded-preview-' + n + '.png');
    }
  }
  const changes = new Map<string,typeof child.changes[number]>();
  for (const item of [...(prior?.changes ?? []), ...child.changes]) {
    const key = item.sheet + '!' + item.cell;
    changes.delete(key);
    changes.set(key, item);
  }
  const edit = Object.freeze({ part, owner, preview, originalPreview: relation.resolvedTarget,
    relationshipId: relation.id, relationshipType: relation.type, workbook: child.ast, changes: Object.freeze([...changes.values()]) });
  const embedded = Object.freeze({ ...poster.pictureSources.embedded, resourceId: preview,
    target: posix.relative(posix.dirname(owner), preview), byteLength: undefined });
  const fallback = Object.freeze({ ...poster, resourceId: preview, pictureSources: Object.freeze({embedded}) });
  const embeddedObject = Object.freeze({ ...object, fallback, pendingWorkbook: true as const });
  const apply = (shape: PresentationDrawing) => Object.freeze({ ...shape, embeddedObject, workbookAst: child.ast, meta: dirtyNodeMeta(element.meta) });
  const updated = { ...slide, elements: updateElement(slide.elements, element.id, apply),
    ...(slide.directElements ? { directElements: updateElement(slide.directElements, element.id, apply) } : {}) };
  const result = rootChange(ast, { nodeId, dirtyFields: ['embeddedWorkbook'],
    presentation: { ...ast.presentation, slides: replaceSlide(ast.presentation.slides, slideIndex, updated) },
    structuralChange: { kind: 'replace', nodeId, field: 'embeddedWorkbook' },
    inverse: { kind: 'pptx.internal.restore', commandKind: command.kind } });
  return Object.freeze({ ...result, ast: Object.freeze({ ...result.ast,
    resourcePaths: Object.freeze([...new Set([...ast.resourcePaths, preview])].sort()),
    resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes, [preview]: 'image/png' }),
    embeddedWorkbookEdits: Object.freeze({ ...ast.embeddedWorkbookEdits, [part]: edit }) }) });
}

// A combination chart can contain workbook series and independent c:numLit
// series. Editing the latter must never publish a workbook or rebuild a cache.
function setLiteralPlotValues(ast: PresentationSnapshot, target: ShapeTarget, command: PresentationEdit) {
  const { plotIndex } = command;
  const chart = target.element;
  if (typeof plotIndex !== 'number') throw new Error('PPTX chart plot has no editable literal values');
  const plotsBefore = chart.plots;
  const plot = plotsBefore?.[plotIndex];
  if (chart.type !== 'chart' || !Number.isSafeInteger(plotIndex) || plotIndex < 0 || !plotsBefore || !plot?.editableValues) {
    throw new Error('PPTX chart plot has no editable literal values');
  }
  if (command.title !== undefined || command.dataScope !== undefined || !isList(command.series)
      || command.series.some((item:NonNullable<PresentationEdit['series']>[number])=>!item || !isList(item.values)
        || Object.keys(item).some(key=>key!=='index' && key!=='values'))) {
    throw new Error('PPTX literal plot edits accept only series indices and values');
  }
  const changes = validateChartSeries(command.series);
  const series = [...plot.series];
  const edits: Readonly<{ index: number; points: readonly Readonly<{ index: number; before: number; value: number }>[] }>[] = [];
  const inverse: Readonly<{ index: number; values: readonly (string | number)[] }>[] = [];
  const logarithmic = chart.axes?.some(axis=>typeof axis.id === 'string' && plot.axisIds.includes(axis.id) && axis.type==='value' && axis.logBase);
  for (const change of changes) {
    const position = series.findIndex(s=>s.index===change.index);
    const previous = series[position];
    if (!previous || !change.values || previous.values.length !== change.values.length) {
      throw new Error('PPTX literal plot series index or point count is invalid');
    }
    const values = Object.freeze(change.values);
    const patches: Readonly<{ index: number; before: number; value: number }>[] = [];
    for (const [index,value] of values.entries()) {
      const before = previous.values[index];
      if (value===before) continue;
      if (typeof before !== 'number' || !Number.isFinite(before) || typeof value !== 'number' || !Number.isFinite(value) || logarithmic && value<=0) {
        throw new Error('PPTX literal plot requires valid numbers at existing points');
      }
      patches.push(Object.freeze({index,before,value}));
    }
    if (!patches.length) continue;
    const literal = previous.sources?.values;
    const cache = literal?.cache;
    if (!literal || !cache?.levels[0]) throw new Error('PPTX literal chart cache is missing');
    const points = cache.levels[0].map(point=>values[point.index]===previous.values[point.index] ? point :
      Object.freeze({...point,value:String(values[point.index])}));
    const updated = Object.freeze({...literal,cache:Object.freeze({...cache,levels:Object.freeze([Object.freeze(points)])})});
    series[position] = Object.freeze({...previous,values,sources:Object.freeze({...previous.sources,values:updated})});
    edits.push(Object.freeze({index:change.index,points:Object.freeze(patches)}));
    inverse.push(Object.freeze({index:change.index,values:previous.values}));
  }
  if (!edits.length) return noChange(ast);
  const published = Object.freeze(series);
  const plots = plotsBefore.map((p,i)=>i===plotIndex ? Object.freeze({...p,series:published}) : p);
  const drawing = {plots:Object.freeze(plots),...(plotIndex===0?{series:published}:{})};
  const identity = {kind:'presentation.setChartData' as const,slideId:target.slide.id,shapeId:chart.id,plotIndex};
  return updateChartDrawing(ast,target,drawing,Object.freeze({...identity,literalEdits:Object.freeze(edits)}),
    'chartData',Object.freeze({...identity,series:Object.freeze(inverse)}));
}

function editableSeriesChart(shape: PresentationDrawing): shape is PresentationDrawing & {
  series: readonly import('./chartSeries.js').Series[]; chartType:string;
} {
  return shape.type === 'chart' && typeof shape.chartType === 'string' && Boolean(shape.series?.every(item => 'bubbleSizes' in item));
}

function setChartData(ast: PresentationSnapshot, command: PresentationEdit) {
  if (command.plotIndex !== undefined) {
    return setLiteralPlotValues(ast,shapeContext(ast,command.slideId,command.shapeId),command);
  }
  if (command.dataScope !== undefined && command.dataScope !== 'selection' && command.dataScope !== 'shared') {
    throw new TypeError('Unsupported chart data scope');
  }
  const target = shapeContext(ast, command.slideId, command.shapeId);
  const owners = chartSourceOwners(ast.presentation, target.element);
  if (command.dataScope === 'shared') return editSharedChartOwners(ast, target, command, owners);
  return editChartOwner(ast, target, command, { detached: owners.length > 1 });
}

function editSharedChartOwners(ast: PresentationSnapshot, target: ShapeTarget, command: PresentationEdit, owners: ReturnType<typeof chartSourceOwners>) {
  if (owners.length < 2 || owners.some(item => item.kind !== 'chart' || !item.partPath)) {
    throw new Error('There is no shared chart workbook at this revision');
  }
  const workbookPart = target.element.sourceWorkbook?.partPath;
  if (!workbookPart) throw new Error('Missing shared PPTX chart workbook');
  const chartParts = new Set(owners.map(owner => owner.partPath));
  for (const links of ast.source.relationshipSets) {
    if (!chartParts.has(links.sourcePart) && links.relationships.some((link) => link.resolvedTarget === workbookPart)) {
      throw new Error('The shared workbook also has an unsupported owner');
    }
  }
  const peers: { slideIndex: number; slide: PresentationSlide; element: PresentationDrawing; nodeId: string }[] = [];
  for (const owner of owners) {
    const primary = owner.slideId === command.slideId && owner.shapeId === command.shapeId;
    const context = primary ? target : shapeContext(ast, owner.slideId, owner.shapeId);
    const { element } = context;
    if (!element.editableData || !element.workbookAst || element.workbookAst.signed || element.locks?.noSelect
        || (element.plots?.length ?? 0) > 1 || element.sourceWorkbook?.partPath !== workbookPart) {
      throw new Error('One of the shared charts cannot be edited safely');
    }
    if (!primary) peers.push(context);
  }
  const first = editChartOwner(ast, target, command, { workbookPart });
  if (!first.changed) return first;
  const primary = shapeContext(first.ast, command.slideId, command.shapeId).element;
  const primaryEdit = first.ast.chartDataEdits.at(-1);
  if (primaryEdit?.kind !== 'presentation.setChartData' || !primaryEdit.sharedBinding) throw new Error('Missing PPTX chart workbook publication');
  const publication = primaryEdit.sharedBinding.publication;
  const changes = publication.changes;
  const values = Object.fromEntries(changes.map(({ sheet, cell, value }) => [sheet.toLowerCase() + '!' + cell, value]));
  let next = first.ast;
  const results = [first];
  for (const context of peers) {
    // Validation located every peer before starting the edit. Only reuse a
    // different, immutable page at its original position in the live AST.
    // The first edit and any previous peer may have replaced the page.
    const { slide, slideIndex, element } = context;
    const peer = slide !== target.slide && next.presentation.slides[slideIndex] === slide && isSealedPptxSnapshot(slide)
      ? context : shapeContext(next, slide.id, element.id);
    const sameChart = peer.element.partPath === primary.partPath;
    if (!sameChart && !changes.length) continue;
    if (!editableSeriesChart(peer.element)) throw new Error('PPTX shared chart series are unavailable');
    const fields = sameChart ? command : pptxSeriesForWorkbookCells(peer.element, values, false);
    const update = editChartOwner(next, peer, { ...fields, kind: command.kind, slideId: slide.id,
      shapeId: element.id, dataScope: 'shared' }, { workbookPart, syncedBook: primary.workbookAst, publication });
    if (update.changed) {
      results.push(update);
      next = update.ast;
    }
  }
  return Object.freeze({ ...first, ast: next, changedNodeIds: Object.freeze(results.flatMap(item => item.changedNodeIds)),
    structuralChanges: Object.freeze(results.flatMap(item => item.structuralChanges)),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }) });
}

function editChartOwner(ast: PresentationSnapshot, target: ShapeTarget, command: PresentationEdit, { detached, workbookPart, syncedBook, publication }: ChartOwnerOptions) {
  if (!editableSeriesChart(target.element)) throw new TypeError(`PPTX shape is not a chart: ${command.shapeId}`);
  if (!isList(command.series) || command.series.length !== target.element.series.length) {
    throw new TypeError(`PPTX chart data must address every existing series (${target.element.series.length})`);
  }
  if (target.element.editableData === false) throw new Error('PPTX chart requires an editable workbook inside the presentation');
  if (command.title !== undefined && typeof command.title !== 'string') throw new TypeError('PPTX chart title must be text');
  const validated = validateChartSeries(command.series);
  const xy = ['scatter','bubble'].includes(target.element.chartType);
  for (const item of validated) {
    if (xy && item.categories || !xy && item.xValues || item.bubbleSizes && target.element.chartType !== 'bubble') {
      throw new TypeError('PPTX chart series field does not match the plot type');
    }
  }
  const original: readonly import('./chartSeries.js').Series[] = target.element.series;
  const positions = new Map(original.map((series, position) => [series.index, position]));
  let changedValues = false;
  if (target.element.sourceWorkbook?.kind === 'embedded') {
    const fields = [['name', 'nameFormula'], [xy ? 'xValues' : 'categories', 'categoryFormula'],
      ['values', 'valueFormula'], ['bubbleSizes', 'bubbleFormula']] as const;
    const sources = new Map<string, string | readonly (string | number)[]>();
    for (const item of validated) {
      const previous = original[positions.get(item.index) ?? -1];
      if (!previous) throw new Error(`PPTX chart series was not found: ${item.index}`);
      for (const [field, formula] of fields) {
        if (item[field] === undefined || !previous[formula] || JSON.stringify(item[field]) === JSON.stringify(previous[field])) continue;
        const key = previous[formula].toLowerCase();
        if (sources.has(key) && JSON.stringify(sources.get(key)) !== JSON.stringify(item[field])) {
          throw new Error('PPTX chart series disagree on the shared workbook source ' + previous[formula]);
        }
        // Validated values are copied verbatim to the corresponding series.
        // A shared formula may propagate this change, never reverse it.
        if (field === 'values') changedValues = true;
        sources.set(key, item[field]);
      }
    }
    // Only mutate the private field records created by validateChartSeries.
    if (sources.size) for (const item of validated) {
      const previous = original[positions.get(item.index) ?? -1];
      if (!previous) throw new Error('Missing PPTX chart series');
      for (const [field, formula] of fields) {
        const key = previous[formula]?.toLowerCase();
        const shared = key ? sources.get(key) : undefined;
        if (shared === undefined) continue;
        if (field === 'name') {
          if (typeof shared !== 'string') throw new Error('PPTX chart name must refer to a single cell');
          item.name = shared;
        } else if (field === 'categories') {
          if (typeof shared === 'string' || !shared.every(point => typeof point === 'string')) throw new Error('PPTX chart categories require text cells');
          item.categories = shared;
        } else {
          if (typeof shared === 'string') throw new Error('PPTX chart points require a series');
          item[field] = shared;
        }
      }
    }
  }
  const series = [...original];
  const submitted: Readonly<{ index: number; name?: string; categories?: readonly string[]; values?: readonly (string |
    number)[]; xValues?: readonly (string | number)[]; bubbleSizes?: readonly (string | number)[] }>[] = [];
  const inverseSeries: NonNullable<PresentationEdit['series']>[number][] = [];
  for (const item of validated) {
    const position = positions.get(item.index);
    const previous = position === undefined ? undefined : original[position];
    if (!previous || position === undefined) throw new Error(`PPTX chart series was not found: ${item.index}`);
    // Both records describe the same fields. Preserve submission order and
    // share only frozen data with the published drawing.
    const fields = { ...item };
    const inverse: NonNullable<PresentationEdit['series']>[number] = { index: item.index };
    for (const field of ['name', 'categories', 'values', 'xValues', 'bubbleSizes'] as const) {
      if (item[field] === undefined) continue;
      if (field === 'name') inverse.name = previous.name;
      else if (previous[field] !== undefined) inverse[field] = previous[field];
      if (field === 'categories' && item.categories) fields.categories = Object.freeze([...item.categories]);
      else if (field !== 'name' && field !== 'categories') fields[field] = Object.freeze([...item[field]]);
    }
    submitted.push(Object.freeze(fields));
    inverseSeries.push(Object.freeze(inverse));
    const next = { ...previous, ...fields, index: previous.index };
    if (item.xValues !== undefined) next.categories = Object.freeze(item.xValues.map(String));
    if (previous.sources) {
      const sources = updatePptxNativeChartCache(previous, item);
      if (sources) next.sources = sources;
      else delete next.sources;
    }
    series[position] = Object.freeze(next);
  }
  const title = command.title === undefined ? target.element.title : command.title;
  if (!changedValues && title === target.element.title && JSON.stringify(series) === JSON.stringify(target.element.series)) {
    if (!syncedBook || syncedBook === target.element.workbookAst) return noChange(ast);
    // Its chart does not read the changed cells. Publish just the new child
    // workbook snapshot, without rewriting the chart's unrelated caches.
    if (!workbookPart || !publication || !target.element.partPath) throw new Error('Missing PPTX shared chart binding');
    const edit = Object.freeze({
      kind: 'presentation.setChartData', ...optionalField('slideId', command.slideId), ...optionalField('shapeId', command.shapeId),
      sharedBinding: Object.freeze({ chartPart: target.element.partPath, workbookPart, publication, workbookOnly: true }),
    });
    return updateChartDrawing(ast, target, { workbookAst: syncedBook }, edit, 'chartSource',
      { kind: 'pptx.internal.restore', commandKind: command.kind });
  }
  const nextSeries = Object.freeze(series);
  const scale = target.element.chartAppearance?.scale;
  if (scale && 'logBase' in scale && scale.logBase !== undefined && !canUsePptxLogScale(nextSeries,scale)) {
    throw new Error('PPTX logarithmic scale requires positive values and bounds');
  }
  const changes = capturePptxChartWorkbookCells(target.element, validated, positions, target.element.titleFormula,
    title === target.element.title ? undefined : title);
  const workbook = target.element.workbookAst;
  if (changes && !workbook) throw new Error('PPTX chart requires an editable workbook inside the presentation');
  const child = changes && workbook && editChartWorkbookAst(workbook, changes.values, changes.numericPoints);
  if (child && workbook) checkWorkbookInputs(workbook,child.changes);
  const drawing = omitUndefined({
    ...target.element, title, series: nextSeries,
    ...(detached ? { detachedData: true } : {}),
    ...(syncedBook || child ? { workbookAst: syncedBook ?? child?.ast } : {}),
    ...(target.element.chartAppearance ? { chartAppearance: dataSeriesAppearance(target.element.chartAppearance,nextSeries) } : {}),
    ...(target.element.plots?.[0] ? {
      plots: Object.freeze([Object.freeze({ ...target.element.plots[0], series: nextSeries }), ...target.element.plots.slice(1)]),
    } : {}),
  });
  if (workbookPart && !target.element.partPath) throw new Error('PPTX shared chart part is missing');
  const edit = Object.freeze(omitUndefined({
    ...command, kind: 'presentation.setChartData' as const,
    // Every owner carries the same child AST change. A subset (clipboard,
    // duplication or deletion) may no longer contain the originating frame.
    sharedBinding: workbookPart && target.element.partPath ? Object.freeze({ chartPart: target.element.partPath, workbookPart,
      publication: publication ?? Object.freeze({ changes: child?.changes ?? Object.freeze([]) }),
    }) : undefined,
    workbookChanges: syncedBook ? [] : child?.changes ?? [],
    series: Object.freeze(submitted),
  }));
  return updateChartDrawing(ast, target, drawing, edit, 'chartData', {
    kind: 'presentation.setChartData', slideId: target.slide.id, shapeId: target.element.id,
    ...(command.title === undefined ? {} : { title: target.element.title }),
    series: Object.freeze(inverseSeries),
  });
}

// Keep explicit clears through the overlay. Dropping titleFormula early would keep a stale workbook link.
type ChartClears = 'titleFormula' | 'compatibility' | 'chartAppearance' | 'axes' | 'plotAxisIds';
type ChartPatch = Omit<DrawingPatch, ChartClears> & { [K in ChartClears]?: PresentationDrawing[K] | undefined };
function updateChartDrawing(ast: PresentationSnapshot, target: ShapeTarget, drawing: ChartPatch, edit: import('../presentationTypes.js').ChartDataEdit, field: string, inverse: PresentationEdit) {
  const authored = (element: PresentationDrawing) => {
    const updated={ ...element, ...drawing, meta: dirtyNodeMeta(target.element.meta) };
    if (field==='chartFields' && !drawing.chartFields) delete updated.chartFields;
    return Object.freeze(omitUndefined(updated));
  };
  const updated = {
    ...target.slide, elements: updateElement(target.slide.elements, target.element.id, authored),
    ...(target.slide.directElements ? { directElements: updateElement(target.slide.directElements, target.element.id, authored) } : {}),
  };
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, updated);
  const result = rootChange(ast, {
    nodeId: target.nodeId,
    dirtyFields: [field],
    structuralChange: { kind: 'replace', nodeId: target.nodeId, field },
    inverse,
    presentation: { ...ast.presentation, slides },
  });
  return Object.freeze({
    ...result,
    ast: Object.freeze({ ...result.ast, chartDataEdits: Object.freeze([...ast.chartDataEdits, edit]) }),
  });
}

function setShapeGeometry(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  const authored = findElement(target.slide.directElements ?? target.slide.elements, target.element.id);
  const change = editPptxShapeGeometry(omitUndefined({ ...target.element, geometry: authored?.geometry }), readShapeGeometry(command));
  if (!change) return noChange(ast);
  const { field, geometry } = change;
  const elements = updateElement(target.slide.elements, target.element.id,
    element => Object.freeze({ ...element, geometry, meta: dirtyNodeMeta(element.meta) }));
  const directElements = target.slide.directElements && updateElement(target.slide.directElements, target.element.id,
    element => Object.freeze({ ...element, geometry }));
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, { ...target.slide, elements, directElements });
  const result = rootChange(ast, {
    nodeId: target.nodeId, dirtyFields: [field], presentation: { ...ast.presentation, slides },
    structuralChange: { kind: 'property', nodeId: target.nodeId, property: 'geometry', before: target.element.geometry, after: geometry },
    inverse: { kind: 'pptx.internal.restore', commandKind: command.kind },
  });
  return { ...result, changedParts: Object.freeze([target.slide.partPath]) };
}

function setShapeTransform(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  const flatLine = target.element.type === 'connector' || isStraightDrawingLinePreset(target.element.geometry?.preset);
  const property = command.transformProperty;
  let nextBounds = command.bounds && { ...command.bounds };
  let rotation = command.rotation ?? target.element.rotation;
  if (property !== undefined) {
    const { bounds, locks, type } = target.element;
    if (!['x', 'y', 'width', 'height', 'rotation'].includes(property) || typeof command.value !== 'number' || !Number.isFinite(command.value)) {
      throw new TypeError('PPTX shape transform property requires a supported coordinate and a finite value');
    }
    if (property === 'rotation') {
      nextBounds = bounds;
      rotation = command.value;
    } else {
      nextBounds = { ...bounds, [property]: command.value };
      if ((property === 'width' || property === 'height') && (locks?.noChangeAspect ?? (type === 'image'))) {
        const linked = property === 'width' ? 'height' : 'width';
        // An axis-aligned line has a real zero extent. A locked resize must
        // keep that axis zero instead of turning the line into a diagonal.
        if (flatLine && bounds[property] === 0) {
          if (command.value !== 0) throw new Error('PPTX aspect-ratio change is locked for this line (noChangeAspect)');
        } else {
          nextBounds[linked] = flatLine && bounds[linked] === 0 ? 0 : Math.max(1, Math.round(bounds[linked] * command.value / bounds[property]));
        }
      }
    }
  }
  const bounds = freezeBounds(nextBounds, flatLine);
  const value = Object.freeze({
    bounds,
    ...optionalField('rotation', rotation),
    ...optionalField('flipHorizontal', command.flipHorizontal ?? target.element.flipHorizontal),
    ...optionalField('flipVertical', command.flipVertical ?? target.element.flipVertical),
  });
  const previous = Object.freeze({
    bounds: target.element.bounds,
    ...optionalField('rotation', target.element.rotation),
    ...optionalField('flipHorizontal', target.element.flipHorizontal),
    ...optionalField('flipVertical', target.element.flipVertical),
  });
  if (JSON.stringify(previous) === JSON.stringify(value)) return noChange(ast);
  assertShapeTransformUnlocked(target.element, previous, value);
  if (retainedModelBranch(ast, target.slide, target.element.id))
    throw new Error('PPTX 模型含保留扩展，无法安全同步模型视口与预览图变换。');
  const elements = updateElement(target.slide.elements, target.element.id, (element) => Object.freeze({
    ...element,
    ...value,
    ...(element.geometry && (bounds.width !== previous.bounds.width || bounds.height !== previous.bounds.height)
      ? optionalField('geometry', resolveDrawingShapeGeometry(element.geometry, bounds.width, bounds.height)) : {}),
    transformExplicit: true, meta: dirtyNodeMeta(element.meta),
  }));
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, { ...target.slide, elements });
  return rootChange(ast, {
    nodeId: target.nodeId,
    dirtyFields: ['transform'],
    structuralChange: { kind: 'property', nodeId: target.nodeId, property: 'transform', before: previous, after: value },
    inverse: { kind: command.kind, ...optionalField('slideId', command.slideId), ...optionalField('shapeId', command.shapeId), ...previous },
    presentation: { ...ast.presentation, slides },
  });
}

function assertShapeTransformUnlocked(shape: PresentationDrawing, previous: ShapeGeometry, next: ShapeGeometry) {
  const moved = previous.bounds.x !== next.bounds.x || previous.bounds.y !== next.bounds.y;
  const resized = previous.bounds.width !== next.bounds.width || previous.bounds.height !== next.bounds.height;
  if (moved && shape.locks?.noMove === true) {
    throw new Error(`PPTX move is locked for shape ${shape.id} (noMove)`);
  }
  if (resized && shape.locks?.noResize === true) {
    throw new Error(`PPTX resize is locked for shape ${shape.id} (noResize)`);
  }
  if (resized && shape.locks?.noChangeAspect === true
    && !pptxAspectRatioMatches(previous.bounds, next.bounds)) {
    throw new Error(`PPTX aspect-ratio change is locked for shape ${shape.id} (noChangeAspect)`);
  }
  if (previous.rotation !== next.rotation && shape.locks?.noRot === true) {
    throw new Error(`PPTX rotation is locked for shape ${shape.id} (noRot)`);
  }
}

function setDrawingEffect(ast: PresentationSnapshot, command: PresentationEdit) {
  const target = shapeContext(ast, command.slideId, command.shapeId);
  const picture = command.kind === 'presentation.setPictureEffect';
  const table = !picture && target.element.type === 'table';
  if (picture ? target.element.type !== 'image' : !table && target.element.type !== 'shape') {
    throw new TypeError(picture ? 'PPTX picture effects require a still picture' : 'PPTX shape effects require a drawing shape');
  }
  if (target.element.locks?.noSelect === true) throw new Error('PPTX drawing effects are locked (noSelect)');
  if (!(table ? !target.element.tableEffectGraph : picture ? target.element.canEditPictureEffects : target.element.canEditShapeEffects)) {
    throw new Error('PPTX drawing object has a complex effect container');
  }
  const { effect } = command;
  if (!isPptxDrawingEffect(effect)) throw new TypeError('Unsupported PPTX drawing effect');
  if (table && !['outerShdw','reflection'].includes(effect)) throw new Error('Unsupported PPTX table effect');
  const field = table ? 'tableEffects' : 'effects';
  const previous = target.element[field] ?? [];
  if (previous.filter((item: Record<string, unknown>) => item.type === effect).length > 1) throw new Error('PPTX drawing object contains duplicate effects');
  if (command.settings === undefined) throw new TypeError('Missing PPTX drawing effect settings');
  const source = command.settings === null ? null : normalizePptxDrawingEffect(effect, command.settings);
  const value = source && pptxDrawingEffectAppearance(effect, source);
  const originalIndex = previous.findIndex((item: Record<string, unknown>) => item.type === effect);
  if (value === null && originalIndex < 0) return noChange(ast);
  if (value && originalIndex >= 0 && JSON.stringify(value) === JSON.stringify(previous[originalIndex])) return noChange(ast);

  const effects: (typeof previous[number] | NonNullable<typeof value>)[] = [...previous];
  if (originalIndex >= 0) {
    effects.splice(originalIndex, 1, ...(value ? [value] : []));
  } else if (value) {
    const later = pptxDrawingEffectOrder.slice(pptxDrawingEffectOrder.indexOf(effect) + 1);
    const following = effects.findIndex(item => later.includes(item.type));
    effects.splice(following < 0 ? effects.length : following, 0, value);
  }
  const next = Object.freeze(effects);
  const elements = updateElement(target.slide.elements, target.element.id, element => Object.freeze({
    ...element, [field]: table && !next.length ? undefined : next, meta: dirtyNodeMeta(element.meta),
  }));
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, { ...target.slide, elements });
  const result = rootChange(ast, {
    nodeId: target.nodeId,
    dirtyFields: [field],
    structuralChange: { kind: 'property', nodeId: target.nodeId, property: field, before: previous, after: next },
    inverse: { kind: 'pptx.internal.restore', commandKind: command.kind },
    presentation: { ...ast.presentation, slides },
  });
  const writeback = Object.freeze({ kind: command.kind, slideId: target.slide.id, shapeId: target.element.id,
    ...(table ? { table:true } : {}), effect, source: source && Object.freeze({ attrs: Object.freeze(source.attrs),
      ...(source.color ? { color: Object.freeze(source.color) } : {}) }),
  });
  return Object.freeze({
    ...result,
    changedParts: Object.freeze([target.slide.partPath]),
    ast: Object.freeze({ ...result.ast, drawingEffectEdits: Object.freeze([...(ast.drawingEffectEdits ?? []), writeback]) }),
  });
}

function resetShapeStyle(ast: PresentationSnapshot, command: PresentationEdit) {
  if (!command.reset || !['line','fill','theme'].includes(command.reset) ||
    command.line !== undefined || command.fill !== undefined || command.gradientStop !== undefined) {
    throw new TypeError('Choose just one shape style reset: line, fill or theme');
  }
  const {slide,slideIndex,nodeId,element} = shapeContext(ast, command.slideId, command.shapeId);
  const source = element.styleInheritance;
  const reset = command.reset;
  const theme = reset === 'theme';
  if (theme && !source) return noChange(ast);
  if (!['shape','connector','group','image','video','audio'].includes(element.type)
      || (reset === 'fill' && !['shape','group'].includes(element.type))
      || (reset === 'line' && element.type === 'group')) throw new Error('Drawing cannot reset this shape style');
  const template = templateAppearance(ast,element.placeholderSources);
  const pending = new Set(ast.dirtyFields[nodeId] ?? []);
  type Reset = { [K in 'fill' | 'line' | 'effects' | 'styleInheritance']?: PresentationDrawing[K] | undefined };
  const changes: Reset = {}, direct: Reset = {};
  const inherited = theme ? undefined : source;
  const local = reset === 'fill' ? 'localFill' : 'localLine';
  if (inherited?.[local] === false && !pending.has(reset) &&
      (reset !== 'fill' || !pending.has('pictureFill'))) return noChange(ast);
  for (const [property, localField] of [['fill', 'localFill'], ['line', 'localLine'], ['effects', 'localEffects']] as const) {
    const key = property.charAt(0).toUpperCase()+property.slice(1);
    if (theme) {
      if (pending.has(property) || property === 'fill' && pending.has('pictureFill')
          || source?.[localField] && !pending.has('reset'+key)) continue;
    } else if (reset !== property) continue;
    if (property === 'effects') {
      direct.effects = Object.freeze([]);
      changes.effects = template.effects ?? direct.effects;
    } else if (property === 'fill') {
      direct.fill = inherited?.fill;
      changes.fill = inherited?.fill ?? template.fill;
    } else {
      direct.line = inherited?.line;
      changes.line = inherited?.line ?? template.line;
    }
  }
  if (theme) changes.styleInheritance = direct.styleInheritance = undefined;
  else {
    if (source) changes.styleInheritance = direct.styleInheritance = Object.freeze({
      ...source, [local]: false,
    });
    pending.delete(reset);
    if (reset === 'fill') for (const field of ['pictureFill','pictureFillPlacement']) pending.delete(field);
  }
  const next = {...slide,
    elements:updateElement(slide.elements,element.id,item=>Object.freeze(omitUndefined({...item,...changes,meta:dirtyNodeMeta(item.meta)}))),
    directElements:slide.directElements && updateElement(slide.directElements,element.id,item=>Object.freeze(omitUndefined({...item,...direct}))),
  };
  return rootChange({...ast,dirtyFields:Object.freeze({...ast.dirtyFields,[nodeId]:Object.freeze([...pending])})}, {
    nodeId, dirtyFields:['reset'+reset.charAt(0).toUpperCase()+reset.slice(1)],
    structuralChange:{kind:'property',nodeId,property:'style',reset},
    inverse:{kind:'pptx.internal.restore',commandKind:command.kind},
    presentation:{...ast.presentation,slides:replaceSlide(ast.presentation.slides,slideIndex,next)},
  });
}

function setShapeStyle(ast: PresentationSnapshot, command: PresentationEdit) {
  if (command.reset !== undefined) return resetShapeStyle(ast, command);
  if (command.fill === undefined && command.line === undefined && command.gradientStop === undefined) throw new TypeError('fill or line is required');
  const target = shapeContext(ast, command.slideId, command.shapeId);
  if (command.gradientStop !== undefined) {
    const fill = target.element.fill, patch = command.gradientStop;
    if (command.fill !== undefined || fill?.kind !== 'gradient' || !('stops' in fill) || !fill.stops ||
      !Number.isSafeInteger(patch?.index) || !fill.stops[patch.index] ||
      Object.keys(patch).some(key => !['index','color','position','transparency'].includes(key)) ||
      Object.keys(patch).length < 2) throw new TypeError('PPTX gradient stop requires one existing index and a partial change');
    const selected = fill.stops[patch.index];
    if (!selected) throw new TypeError('Missing PPTX gradient stop');
    const stop: {
      position: number; color?: string; transparency?: number; scheme?: string;
      schemeTransforms?: readonly {type: string; amount: number}[]; colorSource?: object;
    } = { ...selected };
    for (const key of ['position','transparency'] as const) if (patch[key] !== undefined) {
      const value = patch[key];
      if (!Number.isFinite(value) || value < 0 || value > 100) throw new RangeError('PPTX gradient stop percentage out of range');
      stop[key] = Math.round(value * 1000) / 1000;
    }
    if (patch.color !== undefined) {
      if (typeof patch.color !== 'string' || !/^#[0-9a-f]{6}$/iu.test(patch.color)) throw new TypeError('Invalid gradient color');
      stop.color = patch.color.toUpperCase();
      for (const key of ['scheme','schemeTransforms','colorSource'] as const) delete stop[key];
    }
    const stops = fill.stops.map((item,index: number) => patch.index === index ? stop : item);
    if (stops.some((item, i) => item.position < (stops[i-1]?.position ?? 0))) throw new RangeError('PPTX gradient stop order would change');
    command = { ...command, fill: { ...fill, stops } };
  }
  const changes: Pick<DrawingPatch, "line" | "fill" | "styleInheritance"> = {};
  const previous: Pick<DrawingPatch, "fill" | "line"> = {};
  const fields: ('fill'|'line')[] = [];
  if (command.fill !== undefined) {
    changes.fill = command.fill === null ? Object.freeze({ kind: 'none' }) : freezeShapePaint(command.fill);
    if (target.element.fill !== undefined) previous.fill = target.element.fill;
    fields.push('fill');
  }
  if (command.line !== undefined) {
    const line = { ...target.element.line, ...command.line };
    if (command.line?.noFill === true) {
      // A hidden outline overrides inherited theme paint. Passing null
      // still removes the direct outline so the inherited one can show.
      line.kind = 'none';
      for (const key of ['noFill','scheme','color','transparency','colorSource','schemeTransforms','stops','angle','path'] as const) delete line[key];
    } else if (command.line?.color !== undefined) {
      line.kind = 'solid';
      if (!('scheme' in command.line)) delete line.scheme;
      if (!('schemeTransforms' in command.line)) delete line.schemeTransforms;
    }
    if (command.line?.dash !== undefined) delete line.dashPattern;
    if (command.line?.join !== undefined) {
      if (!line.join || !['round','bevel','miter'].includes(line.join)) throw new RangeError('Unknown DrawingML line join');
      if (line.join === 'miter') line.miterLimit ??= 800;
      else delete line.miterLimit;
    }
    // ST_PenAlignment defaults to centered for a new a:ln. Keep the live
    // projection identical to opening the authored line from disk.
    line.alignment ??= 'ctr';
    if (target.element.type === 'image') line.width ??= 0;
    for (const key of ['headEnd','tailEnd'] as const) if (command.line?.[key] !== undefined) {
      if (target.element.type !== 'connector' && !isStraightDrawingLinePreset(target.element.geometry?.preset)) {
        throw new Error('Arrowheads require an open line or connector');
      }
      if (target.element.locks?.noChangeArrowheads) throw new Error('Arrowheads are locked (noChangeArrowheads)');
      const end = Object.assign({ type:'none', width:'med', length:'med' }, target.element.line?.[key], command.line[key]);
      if (!['none','triangle','stealth','diamond','oval','arrow'].includes(end.type) ||
          !['sm','med','lg'].includes(end.width) || !['sm','med','lg'].includes(end.length)) {
        throw new RangeError('Unknown DrawingML arrowhead or size');
      }
      line[key] = Object.freeze(end);
    }
    changes.line = command.line === null || command.line.kind === 'none'
      ? null : freezeShapePaint(line);
    if (target.element.line !== undefined) previous.line = target.element.line;
    fields.push('line');
  }
  // Keep the authored reference and its effective local overrides separate.
  // The materializer needs the direct value (including null for removal),
  // while the live shape must show the theme line after a local reset.
  const inherited = target.element.styleInheritance;
  if (inherited) {
    const localFill = command.fill !== undefined ? true : inherited.localFill;
    const localLine = command.line !== undefined ? changes.line !== null : inherited.localLine;
    if (localFill !== inherited.localFill || localLine !== inherited.localLine)
      changes.styleInheritance = Object.freeze({ ...inherited, localFill, localLine });
  }
  if (!changes.styleInheritance && fields.every(field =>
      field === 'line' && changes.line === null && inherited?.localLine === false ||
      JSON.stringify(previous[field]) === JSON.stringify(changes[field]))) return noChange(ast);
  const projected = changes.line === null && inherited?.line ? { ...changes, line: inherited.line } : changes;
  const elements = updateElement(target.slide.elements, target.element.id, (element) => Object.freeze({
    ...element, ...projected, meta: dirtyNodeMeta(element.meta),
  }));
  const directElements = target.slide.directElements && updateElement(target.slide.directElements, target.element.id,
    element => Object.freeze({ ...element, ...changes }));
  const slides = replaceSlide(ast.presentation.slides, target.slideIndex, { ...target.slide, elements, directElements });
  return rootChange(ast, {
    nodeId: target.nodeId,
    dirtyFields: fields,
    structuralChange: { kind: 'property', nodeId: target.nodeId, property: 'style', before: previous, after: changes },
    inverse: { kind: command.kind, ...optionalField('slideId', command.slideId), ...optionalField('shapeId', command.shapeId), ...previous },
    presentation: { ...ast.presentation, slides },
  });
}

function setNotesText(ast: PresentationSnapshot, command: PresentationEdit, charactersOnly = false) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  if (slide.notes?.bodyIssue) throw new Error('Cannot edit speaker notes: ' + slide.notes.bodyIssue + ' in ' + slide.notes.partPath);
  const previousParagraphs = slide.notes?.paragraphs ?? notesParagraphs(slide.notes);
  const plain = command.paragraphTexts !== undefined;
  let paragraphs: readonly (Readonly<{text:string; runs:readonly Readonly<{text:string}>[]}> | undefined)[],
    paragraphOrigins: readonly (number | null)[] | undefined;
  if (plain) {
    const values = command.paragraphTexts ?? [];
    if (!isList(command.paragraphTexts) || !values.length || values.some(value => typeof value !== 'string')) {
      throw new TypeError('PPTX note paragraphs must be a non-empty array of strings');
    }
    const previous = previousParagraphs.map(paragraph => paragraph.text);
    if (JSON.stringify(command.expectedParagraphTexts) !== JSON.stringify(previous)) {
      throw new Error('PPTX speaker notes changed before the draft could be applied');
    }
    if (JSON.stringify(previous) === JSON.stringify(values)) return noChange(ast);
    const sourceIndices = slide.notes?.paragraphOrigins
      ?? (slide.notes?.paragraphs || !slide.notes?.partPath ? [] : previous.map((_: unknown, index: number) => index));
    const shift = previous.length - values.length;
    let head = 0;
    let tail = values.length;
    while (head < Math.min(previous.length, values.length) && previous[head] === values[head]) head++;
    while (tail > head && tail - 1 + shift >= head && previous[tail - 1 + shift] === values[tail - 1]) tail--;
    const indices = values.map((value, index) => index < head ? index : index >= tail ? index + shift
      : shift === 0 && previous[index] === value ? index : undefined);
    paragraphOrigins = Object.freeze(indices.map(index => index === undefined ? null : sourceIndices[index] ?? null));
    paragraphs = Object.freeze(values.map((value, index) => indices[index] === undefined
      ? Object.freeze({ text: value, runs: Object.freeze(value.split('\n').flatMap((part, line) => [
        ...(line ? [Object.freeze({ text: '\n', break: true })] : []), Object.freeze({ text: part }),
      ])) }) : previousParagraphs[indices[index]]));
  } else if (charactersOnly) {
    if (!command.paragraphs) throw new TypeError('Missing PPTX note paragraphs');
    const supplied = command.paragraphs;
    if (!supplied.every((paragraph): paragraph is EditParagraph & { text: string } => typeof paragraph.text === 'string')) {
      throw new TypeError('Missing PPTX replacement paragraph text');
    }
    paragraphs = supplied;
    paragraphOrigins = slide.notes?.paragraphOrigins ?? (!slide.notes?.paragraphs && slide.notes?.partPath
      ? Object.freeze(previousParagraphs.map((_: unknown, index: number) => index)) : undefined);
  } else paragraphs = freezeParagraphs(command.paragraphs);
  if (!paragraphs.every((paragraph): paragraph is NonNullable<typeof paragraph> => paragraph !== undefined)) {
    throw new Error('Missing PPTX source paragraph');
  }
  const text = paragraphs.map(paragraph => paragraph.text).join('\n');
  if (JSON.stringify(previousParagraphs) === JSON.stringify(paragraphs)) return noChange(ast);
  const nodeId = `pptx:slide:${slide.id}`;
  const { paragraphOrigins: previousOrigins, ...previousNotes } = slide.notes ?? {};
  const notes = Object.freeze({ ...previousNotes, text, paragraphs, ...(paragraphOrigins ? { paragraphOrigins } : {}) });
  const slides = replaceSlide(ast.presentation.slides, slideIndex, {
    ...slide, notes, meta: dirtyNodeMeta(slide.meta),
  });
  return rootChange(ast, {
    nodeId,
    dirtyFields: ['notes'],
    structuralChange: { kind: 'replace', nodeId, field: 'notes' },
    inverse: { kind: command.kind, ...optionalField('slideId', command.slideId), paragraphs: previousParagraphs },
    presentation: { ...ast.presentation, slides },
  });
}

function setSlideBackground(ast: PresentationSnapshot, command: PresentationEdit) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  if (command.background !== null
    && (!command.background || typeof command.background !== 'object' || isList(command.background))) {
    throw new TypeError('PPTX slide background must be an object or null');
  }
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const previous = slide.directBackground;
  const imageEdit = command.kind === 'presentation.setSlideBackgroundImage';
  const previousImage = previous?.fill?.kind === 'image' ? previous.fill : undefined;
  if (imageEdit && command.background === null && !previousImage) return noChange(ast);
  if (imageEdit && command.background === undefined) throw new TypeError('Missing slide background');
  const image = imageEdit && command.background != null
    ? stagePptxPictureFill(ast, slide, previousImage, command.background, {
      placement: normalizePictureFillPlacement(command.background),
      partStem: 'mokrew-background-' + slide.id,
      relationshipStem: 'rIdMokrewBackground' + slide.id,
    }) : undefined;
  const authored = command.background;
  const schemeColor = authored && 'scheme' in authored && authored.scheme && pptxTableThemeColors(slide.theme)[authored.scheme];
  const directBackground = authored === null
    ? undefined
    : Object.freeze({
      kind: 'properties',
      fill: image?.fill ?? normalizeSlideBackground(schemeColor ? { ...authored, color: schemeColor } : authored),
    });
  if (JSON.stringify(previous) === JSON.stringify(directBackground)) return noChange(ast);
  const nodeId = `pptx:slide:${slide.id}`;
  const background = directBackground ?? slide.inheritedBackground;
  const backgroundOrigin = directBackground ? 'slide' : slide.inheritedBackgroundOrigin;
  const slides = replaceSlide(ast.presentation.slides, slideIndex, omitUndefined({
    ...slide,
    directBackground,
    background,
    backgroundOrigin,
    meta: dirtyNodeMeta(slide.meta),
  } as const));
  const partPath = image?.fill.partPath;
  const asset = image?.asset;
  const staged = asset && partPath ? {
    ...ast,
    pictureFillAssets: Object.freeze({ ...ast.pictureFillAssets, [partPath]: asset }),
    resourcePaths: Object.freeze([...new Set([...ast.resourcePaths, partPath])].sort()),
    resourceMimeTypes: Object.freeze({ ...ast.resourceMimeTypes, [partPath]: asset.mimeType }),
  } : ast;
  const result = rootChange(staged, {
    nodeId,
    dirtyFields: ['background'],
    structuralChange: { kind: 'property', nodeId, property: 'background', before: previous, after: directBackground },
    inverse: { kind: 'pptx.internal.restore', commandKind: command.kind },
    presentation: { ...ast.presentation, slides },
  });
  return Object.freeze({ ...result, reportChangedParts: true });
}

function setSlideTransition(ast: PresentationSnapshot, command: PresentationEdit) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  if (command.transition !== null
    && (!command.transition || typeof command.transition !== 'object' || isList(command.transition))) {
    throw new TypeError('PPTX slide transition must be an object or null');
  }
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const previous = slide.transition;
  const options = command.patch && command.transition
    ? patchPptxTransition(previous, command.transition)
    : command.transition;
  const desired = command.transition === null
    ? undefined
    : Object.freeze({
      ...structuredClone(options),
      ...(previous?.sound ? { sound: previous.sound } : {}),
      ...(previous?.stopSound ? { stopSound: true } : {}),
    });
  validatePptxMorphOption(desired);
  if (desired) {
    if (!desired.type) throw new TypeError('Missing PPTX transition type');
    validatePptxExtensionTransition(desired);
    const native = slide.transitionMarkup?.containers.length && previous?.type === desired.type
      && previous?.preset === desired.preset && previous?.invX === desired.invX && previous?.invY === desired.invY;
    if (PPTX_STANDARD_TRANSITION_TYPES.includes(desired.type) || !editablePptxExtensionTransition(desired) && !native) {
      validatePptxTransitionEffect(desired);
    }
    if (desired.speed !== undefined && !['slow', 'med', 'fast'].includes(desired.speed)) {
      throw new TypeError(`PPTX transition speed is invalid: ${desired.speed}`);
    }
    if (desired.advanceOnClick !== undefined && typeof desired.advanceOnClick !== 'boolean') {
      throw new TypeError('PPTX transition.advanceOnClick must be a boolean');
    }
    if (desired.advanceAfterMs !== undefined && (!Number.isSafeInteger(desired.advanceAfterMs)
      || desired.advanceAfterMs < 0 || desired.advanceAfterMs > 0xFFFFFFFF)) {
      throw new TypeError('PPTX transition.advanceAfterMs must be a non-negative integer within unsignedInt');
    }
    if (desired.durationMs !== undefined && (!Number.isFinite(desired.durationMs)
      || desired.durationMs < 0 || desired.durationMs > Number.MAX_SAFE_INTEGER)) {
      throw new TypeError('PPTX transition.durationMs must be non-negative');
    }
  }
  const previousFields: Readonly<Record<string, ProjectedTransition[keyof ProjectedTransition]>> = previous ?? {};
  const desiredFields: Readonly<Record<string, ProjectedTransition[keyof ProjectedTransition]>> = desired ?? {};
  const fields = new Set([...Object.keys(previous ?? {}), ...Object.keys(desired ?? {})]
    .filter(field => previousFields[field] !== desiredFields[field]));
  if (!fields.size) return noChange(ast);
  const transitionMarkup = editPptxTransitionMarkup(slide.transitionMarkup ?? emptyPptxTransitionMarkup(ast, slide), desired, fields);
  const projection = projectPptxTransitionMarkup(transitionMarkup);
  const transition = projection.transition;
  const nodeId = `pptx:slide:${slide.id}`;
  const slides = replaceSlide(ast.presentation.slides, slideIndex, omitUndefined({
    ...slide,
    transitionMarkup,
    transition,
    transitionFallback: projection.transitionFallback,
    meta: dirtyNodeMeta(slide.meta),
  }));
  const update = rootChange(ast, {
    nodeId,
    dirtyFields: ['transition'],
    structuralChange: { kind: 'property', nodeId, property: 'transition', before: previous, after: transition },
    inverse: {
      kind: command.kind,
      slideId: slide.id,
      ...optionalField('transition', previous ? transitionCommandValue(previous) : null),
    },
    presentation: { ...ast.presentation, slides },
  });
  return Object.freeze({ ...update, reportChangedParts: true });
}

function showSelection(presentation: PresentationSnapshot['presentation'], value: PresentationEdit['selection']) {
  if (value === undefined) return presentation.showProperties.selection;
  if (value?.kind === 'all') return Object.freeze({ kind: 'all' });
  if (value?.kind === 'range') {
    const { start, end } = value;
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 1 || end < start || end > presentation.slides.length) {
      throw new RangeError('PPTX show slide range is outside the presentation');
    }
    return Object.freeze({ kind: 'range', start, end });
  }
  if (value?.kind === 'customShow') {
    if (typeof value.id !== 'string' || !presentation.customShows.some(item => item.id === value.id)) {
      throw new Error('PPTX custom show was not found');
    }
    return Object.freeze({ kind: 'customShow', id: value.id });
  }
  throw new TypeError('PPTX show selection kind is invalid');
}

function setShowProperties(ast: PresentationSnapshot, command: PresentationEdit) {
  for (const key of ['loop', 'showScrollbar', 'showNarration', 'showAnimation', 'useTimings'] as const) {
    if (command[key] !== undefined && typeof command[key] !== 'boolean') throw new TypeError('PPTX show flag must be boolean: ' + key);
  }
  const restart = command.restartMilliseconds;
  if (restart !== undefined && (!Number.isSafeInteger(restart) || restart < 0 || restart > 0xffffffff)) {
    throw new RangeError('PPTX kiosk restart time must be an unsigned integer');
  }
  if (command.penColor !== undefined && (typeof command.penColor !== 'string' || !/^#[0-9a-f]{6}$/iu.test(command.penColor))) {
    throw new TypeError('PPTX pen color must be #RRGGBB');
  }
  const previous = ast.presentation.showProperties;
  const mode = command.mode ?? previous.mode;
  if (!['present', 'browse', 'kiosk'].includes(mode)) throw new TypeError(`PPTX show mode is invalid: ${mode}`);
  const penColor = command.penColor?.toUpperCase() ?? previous.penColor;
  const extensions = editShowExtensions(previous,command);
  const value = Object.freeze({
    mode,
    ...(mode === 'browse' ? { showScrollbar: command.showScrollbar ?? previous.showScrollbar ?? true } : {}),
    ...(mode === 'kiosk' ? { restartMilliseconds: command.restartMilliseconds ?? previous.restartMilliseconds ?? 300_000 } : {}),
    loop: command.loop ?? previous.loop,
    showNarration: command.showNarration ?? previous.showNarration,
    showAnimation: command.showAnimation ?? previous.showAnimation,
    useTimings: command.useTimings ?? previous.useTimings,
    selection: showSelection(ast.presentation, command.selection),
    ...(penColor === undefined ? {} : { penColor }),
    ...extensions.values,
  });
  if (JSON.stringify(previous) === JSON.stringify(value)) return noChange(ast);
  return rootChange(ast, {
    nodeId: 'pptx:presentation:show-properties',
    dirtyFields: [...extensions.changes, ...(penColor !== previous.penColor ? ['penColor'] : [])],
    structuralChange: {
      kind: 'property', nodeId: 'pptx:presentation', property: 'showProperties', before: previous, after: value,
    },
    inverse: { kind: command.kind, ...previous,
      ...Object.fromEntries(extensions.changes.map(key => [key,previous[key] ?? null])) },
    presentation: { ...ast.presentation, showProperties: value },
  });
}

const printOutputs = new Set(['slides', 'notes', 'outline', ...PPTX_HANDOUT_COUNTS.map(count => 'handouts' + count)]);
const printBooleanFields = [
  ['frameSlides', 'frame slides'],
  ['printHiddenSlides', 'hidden slides'],
  ['scaleToFitPaper', 'scale to fit paper'],
] as const;

function setPrintProperties(ast: PresentationSnapshot, command: PresentationEdit) {
  const presentation = ast.presentation;
  const previous = presentation.printProperties;
  const values = { ...command };
  if (command.kind === 'presentation.setHandoutLayout') {
    if (!presentation.handoutMasters.some((master: Record<string, unknown>) => master.partPath === command.masterPartPath)) {
      throw new Error('PPTX handout master was not found: ' + command.masterPartPath);
    }
    if (command.count === undefined || !PPTX_HANDOUT_COUNTS.includes(command.count)) {
      throw new TypeError('PPTX handout layout accepts 1, 2, 3, 4, 6 or 9 slides per page');
    }
    values.printWhat = 'handouts' + command.count;
  }
  const next = { ...(previous ?? DEFAULT_PPTX_PRINT_PROPERTIES) };
  const fields: string[] = [];
  const update = <K extends keyof typeof next>(field: K, value: (typeof next)[K]) => {
    if (!previous || next[field] !== value) {
      next[field] = value;
      fields.push(field);
    }
  };
  if (values.handoutOrder !== undefined) {
    if (values.handoutOrder !== 'row' && values.handoutOrder !== 'column') throw new TypeError('Invalid PPTX handout order');
    update('handoutOrder', values.handoutOrder);
  }
  if (values.printWhat !== undefined) {
    if (!printOutputs.has(values.printWhat)) throw new TypeError('Invalid PPTX print output selection');
    update('printWhat', values.printWhat);
  }
  if (values.colorMode !== undefined) {
    if (!['clr', 'gray', 'bw'].includes(values.colorMode)) throw new TypeError('Invalid PPTX print color');
    update('colorMode', values.colorMode);
  }
  for (const [field, label] of printBooleanFields) {
    const value = values[field];
    if (value === undefined) continue;
    if (typeof value !== 'boolean') throw new TypeError('Invalid PPTX print ' + label + ' setting');
    update(field, value);
  }
  if (!fields.length) return noChange(ast);
  const printProperties = Object.freeze(next);
  const partPath = ast.source.presentationPropertiesPart ?? allocatePptxPresentationPropertiesPath(
    presentation.partPath, ast.source.parts.map((part) => part.partPath),
  );
  const handoutMasters = fields.includes('printWhat') || fields.includes('handoutOrder') ? Object.freeze(presentation.handoutMasters.map((master) =>
    Object.freeze({ ...master, printLayout: pptxHandoutPrintLayout(printProperties, partPath) }))) : presentation.handoutMasters;
  const edit = rootChange(ast, {
    nodeId: PPTX_PRINT_PROPERTIES_NODE,
    dirtyFields: fields,
    presentation: { ...presentation, handoutMasters, printProperties },
    structuralChange: {
      kind: 'property', nodeId: PPTX_PRINT_PROPERTIES_NODE, property: 'printProperties',
      before: previous, after: printProperties,
    },
    inverse: { kind: 'pptx.internal.restore', commandKind: command.kind },
  });
  return Object.freeze({ ...edit, reportChangedParts: true });
}

function transitionCommandValue(transition: PresentationSlide['transition']) {
  return structuredClone(transition);
}

function rootChange<T extends {kind:string; nodeId:string}, I extends PresentationEdit>(ast: PresentationSnapshot,
  { dirtyFields = [], inverse, nodeId, presentation, structuralChange }: {
    dirtyFields?: readonly string[]; inverse: I; nodeId: string; presentation: PresentationSnapshot['presentation']; structuralChange: T;
  }) {
  const dirtyNodeIds = addDirtyNode(ast.dirtyNodeIds, nodeId);
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...presentation, meta: rootMeta }),
      dirtyNodeIds,
      dirtyFields: addDirtyFields(ast.dirtyFields, nodeId, dirtyFields),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze(structuralChange)]),
    inverse: Object.freeze(inverse),
  });
}

function shapeContext(ast: PresentationSnapshot, slideId: string | undefined, shapeId: string | undefined) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const element = findElement(slide.elements, shapeId);
  if (!element) throw new Error(`PPTX shape was not found: ${shapeId}`);
  return { slideIndex, slide, element, nodeId: `pptx:shape:${slide.id}:${element.id}` };
}

function replaceSlide(slides: readonly PresentationSlide[], index: number, slide: PresentationSlide) {
  const next = [...slides];
  next[index] = Object.freeze(slide);
  return Object.freeze(next);
}

function freezeBounds(bounds: PresentationDrawing['bounds'] | undefined, flatLine: boolean) {
  if (!bounds || typeof bounds !== 'object' || isList(bounds)) throw new TypeError('PPTX bounds must be an object');
  for (const field of ['x', 'y', 'width', 'height'] as const) {
    if (!Number.isFinite(bounds[field])) throw new TypeError(`PPTX bounds ${field} must be finite`);
  }
  const { width, height } = bounds;
  if (width < 0 || height < 0 || (flatLine ? width === 0 && height === 0 : width === 0 || height === 0)) {
    throw new RangeError(flatLine ? 'A PPTX line must have a nonzero extent' : 'PPTX bounds width and height must be positive');
  }
  return Object.freeze({ x: bounds.x, y: bounds.y, width: bounds.width, height: bounds.height });
}

// Color inputs return lowercase sRGB while the DrawingML projection normalizes
// authored hex values. Keep all live paints in the same form as a cold read.
function freezeShapePaint<T extends object & {kind?:string}>(value: T) {
  const stop = <T extends object>(item: T) => 'color' in item && typeof item.color === 'string' && /^#[0-9a-f]{6}$/iu.test(item.color)
    ? { ...item, color: item.color.toUpperCase() } : item;
  if (!value || typeof value !== 'object' || isList(value)) throw new TypeError('PPTX style value must be an object or null');
  const paint = stop(value);
  return freezeStyleValue({ ...paint,
    ...('stops' in paint && isList(paint.stops) ? { stops: paint.stops.map(entry => {
      if (!entry || typeof entry !== 'object') throw new TypeError('Invalid gradient stop');
      return stop(entry);
    }) } : {}),
    ...('foreground' in paint && paint.foreground && typeof paint.foreground === 'object' ? { foreground: stop(paint.foreground) } : {}),
    ...('background' in paint && paint.background && typeof paint.background === 'object' ? { background: stop(paint.background) } : {}),
  });
}

function freezeStyleValue<T extends {kind?:string}>(value: T): Readonly<T>;
function freezeStyleValue<T extends {kind?:string}>(value: T | null | undefined): Readonly<T> | null;
function freezeStyleValue<T extends {kind?:string}>(value: T | null | undefined) {
  if (value === null) return null;
  if (!value || typeof value !== 'object' || isList(value)) throw new TypeError('PPTX style value must be an object or null');
  return Object.freeze(structuredClone({ kind: value.kind ?? 'solid', ...value }));
}

function notesParagraphs(notes: PresentationSlide['notes']) {
  const body = notes?.elements?.find(({ placeholder, textBody }) => placeholder?.type === 'body' && textBody);
  if (body?.textBody?.paragraphs?.length) return body.textBody.paragraphs;
  return Object.freeze([{ runs: Object.freeze([{ text: notes?.text ?? '' }]), text: notes?.text ?? '' }]);
}

// Repeated property edits retain the same write set. Only share collections
// already sealed by the snapshot walk, never arrays supplied by callers.
function addDirtyNode(current: readonly string[], nodeId: string) {
  const values = new Set(current);
  if (isSealedPptxSnapshot(current) && current.length === values.size && values.has(nodeId)) return current;
  values.add(nodeId);
  return Object.freeze([...values]);
}

function addDirtyFields(current: PresentationSnapshot['dirtyFields'] = {}, nodeId: string, fields: readonly string[]) {
  const previous = current[nodeId];
  const values = new Set(previous ?? []);
  const unchanged = previous && previous.length === values.size;
  for (const field of fields) values.add(field);
  if (unchanged && previous.length === values.size && isSealedPptxSnapshot(current)) return current;
  return Object.freeze({ ...current, [nodeId]: Object.freeze([...values]) });
}

function appendTableEdit(result: MutationResult, command: PresentationEdit) {
  return Object.freeze({
    ...result,
    ast: Object.freeze({
      ...result.ast,
      tableEdits: Object.freeze([...result.ast.tableEdits, Object.freeze({ ...command })]),
    }),
  });
}

function noChange(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}

function* editableTextElements(elements: readonly PresentationDrawing[]): IterableIterator<PresentationDrawing, void, void> {
  for (const element of elements) {
    if (element.locks?.noSelect || element.locks?.noTextEdit) continue;
    yield element;
    if (element.children) yield* editableTextElements(element.children);
  }
}

function findElement(elements: readonly PresentationDrawing[], shapeId: string | undefined): PresentationDrawing | undefined {
  for (const element of elements) {
    if (element.id === shapeId) return element;
    const nested = findElement(element.children ?? [], shapeId);
    if (nested) return nested;
  }
  return undefined;
}

function findTableCell(table: PresentationDrawing, cellId: string | undefined) {
  return table.rows?.flatMap(({ cells }) => cells).find(({ id }: { id: string }) => id === cellId);
}

function updateElement(elements: readonly PresentationDrawing[], shapeId: string, update: (element: PresentationDrawing) => PresentationDrawing): readonly PresentationDrawing[] {
  return Object.freeze(elements.map((element) => {
    if (element.id === shapeId) return update(element);
    if (!element.children) return element;
    const children = updateElement(element.children, shapeId, update);
    return children === element.children ? element : Object.freeze({ ...element, children });
  }));
}

function freezeParagraphs(paragraphs: PresentationEdit['paragraphs']) {
  if (!paragraphs) throw new TypeError('Missing PPTX note paragraphs');
  return Object.freeze(paragraphs.map((paragraph) => {
    if (!paragraph || typeof paragraph !== 'object' || !isList(paragraph.runs)) throw new TypeError('PPTX paragraph runs must be an array');
    const runs = Object.freeze(paragraph.runs.map((run: EditParagraph['runs'][number]) => {
      if (!run || typeof run !== 'object' || typeof run.text !== 'string') throw new TypeError('PPTX run text must be a string');
      return Object.freeze({ ...run });
    }));
    return Object.freeze({ ...paragraph, runs, text: runs.map(({ text }) => text).join('') });
  }));
}

function paragraphsOwnRelationships(paragraphs: readonly EditParagraph[]) {
  return paragraphs.some((paragraph) => paragraph?.bullet?.kind === 'picture'
    || paragraph?.runs?.some(run => run?.hyperlink !== undefined || run?.textPaint?.kind === 'image'));
}
