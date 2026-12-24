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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import type { SlideChangeSnapshot } from '../presentationTypes.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries } from '@mokrew/document/opc/ooxml/index';
import { writeChartExtension } from './chartExtensions.js';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { removeOoxmlDigitalSignatures } from '@mokrew/document/opc/ooxml/digitalSignatures';
import { publishWorkbook } from './embeddedWorkbook.js';
import { writePptxChartSeries } from './chartSeries.js';
import { writePptxChartInsertion } from './chartInsertion.js';
import { writePptxChartAppearance } from './chartAppearance.js';
import {
  applyPptxAddCommentEdit,
  applyPptxChartDataEdit,
  applyPptxConnectorConnectionsEdit,
  applyPptxCommentAuthorEdit,
  applyPptxCommentEdit,
  applyPptxImageCropEdit,
  applyPptxImageFillModeEdit,
  applyPptxMediaBookmarksEdit,
  applyPptxMediaTrimEdit,
  applyPptxMediaNarrationEdit,
  applyPptxNotesTextEdit,
  applyPptxShapeActionEdit,
  applyPptxShapeMetadataEdit,
  applyPptxShapeStructureEdit,
  applyPptxShapeStyleEdit,
  applyPptxShapeTextEdit,
  applyPptxShapeTransformEdit,
  applyPptxShowOrganizationEdit,
  applyPptxShowPropertiesEdit,
  applyPptxSlideSizeEdit,
  applyPptxSlideStructureEdit,
  applyPptxTableCellStyleEdit,
  applyPptxTableCellTextEdit,
  applyPptxTableRangeEdit,
  applyPptxTableStyleEdit,
} from './partWriters.js';
import { applyPptxViewPropertiesEdit } from '../presentation/viewProperties.js';
import { applyPptxShapeTextCharacters } from '../presentation/editorTextTransition.js';
import { writePptxSlideOrder } from '../presentation/editorSlideLifecycle.js';
import { boundSlideContext } from '../presentation/editorXmlSupport.js';
import { writePptxDrawingObjectEffect } from '../presentation/pictureShapeEffects.js';
import { retainPptxCompatibilityBranches } from '../presentation/compatibilityWriteback.js';
import { writePptxTiming } from './timing.js';
import { writePptxSlideTransition } from './slideTransition.js';
import { writePptxTextBody, writeTextRelationships } from './textBody.js';
import { materializePptxRetiredIdentities } from './identityMarkup.js';
import { writePptxCustomXml } from './customXml.js';
import { writePptxExtendedProperties } from './extendedProperties.js';
import { writePptxCustomProperties } from './customProperties.js';
import { writePptxShapePictureFill, writePptxSlideBackground } from './shapePictureFill.js';
import { discardUnreferencedPptxAssets, writePptxMediaInsertion, writePptxMediaResources } from './mediaResources.js';
import { writePptxCopiedSlideDrawingIds, writePptxGroupCopy } from './duplicateShape.js';
import { reconcilePptxDeletedShapeResources, writePptxDeletedShape } from './deletedShape.js';
import { writePptxMergedShapeGeometry } from './mergeShapes.js';
import { writePptxModernComments } from './modernComments.js';
import { writePptxModelCamera } from './modelCamera.js';
import { writePptxPrintProperties } from './printProperties.js';
import { writePptxSlideFrames, writePptxAuxiliaryPaper } from './auxiliaryPaper.js';
import { isPptxMasterDesignDeletion, writePptxMasterDesign, writePptxPlaceholderTransformReset, writePptxThemeDesign } from './slideDesign.js';
import { writePptxDrawingInsertion } from './drawingInsertion.js';
import { writePptxShapeGeometry } from './shapeGeometry.js';
import { writePptxClipboardDrawings } from './clipboardPaste.js';
import { writePptxClipboardFormat } from './shapeFormatBrush.js';
import { writePptxDrawing3d } from './drawing3d.js';
import { writePptxDiagram, writePptxDiagramCreation, writePptxDiagramSplit } from './diagram.js';
import { writePptxDrawingGroup } from './groupShapes.js';
import { writePptxDrawingRevisions } from './drawingRevision.js';
import { writeDrawingExtensions } from './drawingExtensions.js';
import { writeDesignMetadata } from './designMetadata.js';
import { writePptxPictureSources } from './pictureSources.js';
import { writePptxPictureEffects } from './pictureEffects.js';
import { writePptxAttachmentInsertion } from './attachmentInsertion.js';
import { writePptxInkInsertion } from './ink.js';
import { writePptxTableGrid } from './tableGrid.js';
import { writePptxImportedSlides } from './importSlides.js';
import { writePptxTableCellPaint } from '../presentation/editorImagesTables.js';
import { PPTX_PRINT_PROPERTIES_NODE } from '../ast/printProperties.js';
import { PPTX_DEFAULTS_NODE } from '../ast/documentDefaults.js';
import { writeDocumentDefaults } from './documentDefaults.js';

// Commands that allocate slides, themes and parts have to run in their
// original order. Both output paths need the same identity mapping.
function materializeStructure(ast: PresentationSnapshot, sourceEntries: OoxmlArchiveEntries, entries: Map<string, Uint8Array>) {
  const dirtyNodeIds = new Set<string>(ast.dirtyNodeIds);
  const copiedAssets = new Set(Object.keys(ast.transitionSoundAssets ?? {}));
  const retiredTransitionParts = new Set<string>();
  const retiredDesignParts: (typeof ast.structuralEdits)[number][] = [];
  for (const edit of ast.structuralEdits) {
    if (edit.kind === 'pptx.masterDesign') {
      if (isPptxMasterDesignDeletion(edit)) retiredDesignParts.push(edit);
      else entries = writePptxMasterDesign(entries, ast, edit);
    } else if (edit.kind === 'pptx.themeDesign') {
      entries = writePptxThemeDesign(entries, ast, edit);
    } else if (edit.kind === 'presentation.importSlides') {
      writePptxImportedSlides(entries, edit);
    } else if (edit.kind.startsWith('presentation.')
      && (edit.kind.endsWith('CustomShow') || edit.kind.endsWith('Section'))) {
      applyPptxShowOrganizationEdit(entries, { ...edit, placeholder: undefined });
    } else {
      applyPptxSlideStructureEdit(entries, { ...edit, placeholder: undefined });
      if (edit.kind === 'presentation.duplicateSlide' && edit.snapshot) {
        const { snapshot } = edit;
        materializeSlideChanges(entries, snapshot, new Set<string>(snapshot.dirtyNodeIds), retiredTransitionParts, true);
        for (const assets of [snapshot.mediaAssets, snapshot.textPictureAssets, snapshot.pictureFillAssets, snapshot.transitionSoundAssets]) {
          for (const part of Object.keys(assets ?? {})) if (!sourceEntries.has(part)) copiedAssets.add(part);
        }
        for (const shapeEdit of snapshot.shapeStructureEdits) {
          const sources = shapeEdit.kind === 'insertAttachment' || shapeEdit.kind === 'insertInk' ? [shapeEdit.source, shapeEdit.thumbnail]
            : shapeEdit.kind === 'insertPicture' || shapeEdit.kind === 'replacePicture' || shapeEdit.kind === 'paintPicture' ? shapeEdit.sources : [];
          for (const { partPath } of sources) if (!sourceEntries.has(partPath)) copiedAssets.add(partPath);
        }
      }
      if (edit.kind === 'presentation.duplicateSlide' && edit.drawingCreationIds) writePptxCopiedSlideDrawingIds(entries, edit);
    }
  }
  if (ast.slideOrderDirty) {
    writePptxSlideOrder(entries, ast.presentation.partPath, ast.presentation.slides.map((slide) => slide.id));
  }
  if (dirtyNodeIds.has('pptx:presentation:sections')) applyPptxShowOrganizationEdit(entries, {
    kind: 'presentation.writeSectionRoster', sections: ast.presentation.sections,
  });
  return { entries, dirtyNodeIds, copiedAssets, retiredTransitionParts, retiredDesignParts };
}

// Project only the selected pages into a private part overlay. Unchanged
// archive entries are shared by reference. Part writers replace buffers in
// the overlay and must never mutate the source. No document output, history
// metadata, print setup, signature processing or archive is produced here.
export function pptxClipboardParts(ast: PresentationSnapshot, sourceEntries: Map<string, Uint8Array>, slideIds: Iterable<unknown, void, void>) {
  assertAst(ast);
  const selected = new Set(slideIds);
  const slides = ast.presentation.slides.filter(slide => selected.has(slide.id));
  if (!slides.length || slides.length !== selected.size) throw new Error('复制的页面已失效。');
  const { entries, dirtyNodeIds, retiredTransitionParts } = materializeStructure(ast, sourceEntries, new Map(sourceEntries));
  const subset = <T extends { slideId?: string }>(edits: readonly T[] | undefined) => (edits ?? []).filter(edit => !edit.slideId || selected.has(edit.slideId));
  const pageAst = {
    ...ast, presentation: { ...ast.presentation, slides },
    shapeStructureEdits: subset(ast.shapeStructureEdits), tableEdits: subset(ast.tableEdits),
    commentEdits: subset(ast.commentEdits), modernCommentEdits: subset(ast.modernCommentEdits),
    chartDataEdits: subset(ast.chartDataEdits), drawingEffectEdits: subset(ast.drawingEffectEdits),
  };
  materializeSlideChanges(entries, pageAst, dirtyNodeIds, retiredTransitionParts);
  retainPptxCompatibilityBranches(sourceEntries, entries);
  return entries;
}

export function materializePptxPresentationAst(ast: PresentationSnapshot, sourceEntries: OoxmlArchiveEntries, checkedBindings?: Map<string, { partPath: string; relationshipId: string }>) {
  assertAst(ast);
  let { entries, dirtyNodeIds, copiedAssets, retiredTransitionParts, retiredDesignParts } =
    materializeStructure(ast, sourceEntries, cloneEntries(sourceEntries));
  // A plain text or visibility write needs a single syntax tree. Structural
  // commands can allocate or retire physical paths, so always resolve those
  // from the working package instead of using the source slide binding.
  const bindings = !ast.structuralEdits.length && !ast.shapeStructureEdits.length && !ast.slideOrderDirty
    && ast.source?.format === 'pptx' && ast.presentation.conformance === 'transitional'
    && !ast.modifyVerifier && !ast.deliveryCopy && !ast.signatureRemoval && !ast.packageIdentity
    && ast.presentation.package?.specialParts?.signatures?.length === 0 ? checkedBindings : undefined;
  materializeSlideChanges(entries, ast, dirtyNodeIds, retiredTransitionParts, false, bindings);
  for (const edit of retiredDesignParts) entries = writePptxMasterDesign(entries, ast, edit);
  materializePresentationProperties(entries, ast, dirtyNodeIds);
  if (ast.dirtyFields?.['pptx:presentation:slide-size']?.includes('frames')) writePptxSlideFrames(entries, ast.presentation);
  writePptxAuxiliaryPaper(entries, ast.auxiliaryPaperEdits ?? []);
  writePptxCustomProperties(entries, ast);
  writePptxExtendedProperties(entries, ast);
  writePptxCustomXml(entries,ast.customXmlEdits,ast.presentation.conformance);
  materializePptxRetiredIdentities(entries, ast.retiredIdentities);
  discardUnreferencedPptxAssets(entries, copiedAssets);
  discardUnreferencedPptxAssets(entries, retiredTransitionParts, { cleanupUnusedDefaults: true });
  retainPptxCompatibilityBranches(sourceEntries, entries);
  if (ast.packageIdentity) {
    updateOoxmlContentTypes(entries,{overrides:{[ast.presentation.partPath]:ast.packageIdentity.contentType}});
  }
  if (ast.signatureRemoval) removeOoxmlDigitalSignatures(entries);
  return entries;
}

function materializeSlideChanges(entries: Map<string, Uint8Array>, ast: SlideChangeSnapshot, dirtyNodeIds: Set<string>, retiredTransitionParts: Set<string>, copied = false, bindings?: SlideBindings) {
  const overrides: Record<string, string> = {};
  for (const asset of Object.values(ast.transitionSoundAssets ?? {})) {
    if (entries.has(asset.partPath)) continue;
    entries.set(asset.partPath, Buffer.from(asset.dataBase64, 'base64'));
    overrides[asset.partPath] = asset.mimeType;
  }
  if (Object.keys(overrides).length) updateOoxmlContentTypes(entries, { overrides });
  const removedMedia = new Map(ast.shapeStructureEdits.flatMap(({ slideId, transientMedia }) =>
    transientMedia ? [[slideId + ':' + transientMedia.shape.id, transientMedia]] : []));
  const deletionResources = new Map<string, Set<string>>();
  for (const edit of ast.shapeStructureEdits) {
    if (edit.kind === 'insertTable' || edit.kind === 'insertDrawing') writePptxDrawingInsertion(entries, edit);
    else if (edit.kind === 'insertClipboardShapes') writePptxClipboardDrawings(entries, edit);
    else if (edit.kind === 'paintClipboardFormat') {
      const removed = writePptxClipboardFormat(entries, edit);
      if (removed.length) {
        const ids = deletionResources.get(edit.slideId) ?? new Set<string>();
        for (const id of removed) ids.add(id);
        deletionResources.set(edit.slideId, ids);
      }
    }
    else if (edit.kind === 'insertChart') writePptxChartInsertion(entries, edit);
    else if (edit.kind === 'insertPicture' || edit.kind === 'replacePicture' || edit.kind === 'paintPicture') {
      const ids = deletionResources.get(edit.slideId) ?? new Set<string>();
      for (const id of writePptxPictureSources(entries, edit)) if (id) ids.add(id);
      if (ids.size) deletionResources.set(edit.slideId, ids);
    }
    else if (edit.kind === 'insertAttachment') writePptxAttachmentInsertion(entries, edit);
    else if (edit.kind === 'insertInk') writePptxInkInsertion(entries, edit);
    else if (edit.kind === 'mergeShapeGeometry') writePptxMergedShapeGeometry(entries, edit);
    else if (edit.kind === 'splitDiagram') writePptxDiagramSplit(entries, edit);
    else if (edit.kind === 'insertDiagram') {
      const ids = deletionResources.get(edit.slideId) ?? new Set<string>();
      for (const id of writePptxDiagramCreation(entries, edit)) ids.add(id);
      if (ids.size) deletionResources.set(edit.slideId, ids);
    }
    else if (edit.kind === 'insertMedia') writePptxMediaInsertion(entries, ast, edit, removedMedia.get(edit.slideId + ':' + edit.shapeId));
    else if (edit.kind === 'presentation.setConnectorConnections') applyPptxConnectorConnectionsEdit(entries, edit);
    else if (edit.kind === 'groupDrawing' || edit.kind === 'ungroupDrawing') {
      const removed = writePptxDrawingGroup(entries, edit);
      if (removed.length) {
        const ids = deletionResources.get(edit.slideId) ?? new Set<string>();
        for (const id of removed) ids.add(id);
        deletionResources.set(edit.slideId, ids);
      }
    }
    else if (edit.kind === 'presentation.duplicateShape' && edit.snapshot) materializeGroupCopy(entries, edit);
    else if (edit.kind === 'presentation.deleteShape') {
      const ids = deletionResources.get(edit.slideId) ?? new Set<string>();
      for (const id of writePptxDeletedShape(entries, edit)) ids.add(id);
      deletionResources.set(edit.slideId, ids);
    } else applyPptxShapeStructureEdit(entries, edit);
  }
  writePptxMediaResources(entries, ast);
  for (const edit of ast.tableEdits) materializeTableEdit(entries, edit);
  for (const edit of ast.commentEdits) materializeCommentEdit(entries, edit);
  for (const slide of ast.presentation.slides) materializeSlide(entries, ast, slide, dirtyNodeIds, retiredTransitionParts, bindings);
  writePptxModernComments(entries, ast);
  const publications: Parameters<typeof applyPptxChartDataEdit>[2] = new Map<{ changes: readonly import('../presentationTypes.js').WorkbookCellChange[]; }, Map<string, Set<string>>>();
  for (const edit of ast.chartDataEdits) materializeChartEdit(entries, edit, publications, copied);
  for (const edit of ast.drawingEffectEdits ?? []) writePptxDrawingObjectEffect(entries, edit);
  for (const [slideId, ids] of deletionResources) reconcilePptxDeletedShapeResources(entries, slideId, ids);
}

function materializeGroupCopy(entries: Map<string, Uint8Array>, edit: Extract<import('../presentationTypes.js').ShapeStructureEdit, { kind: 'presentation.duplicateShape' }>) {
  writePptxGroupCopy(entries, edit);
  const { slideId, snapshot } = edit;
  const dirtyFields = Object.fromEntries(Object.entries(snapshot.dirtyFields).map(([shapeId, fields]) =>
    [`pptx:shape:${slideId}:${shapeId}`, fields]));
  const dirtyIds = new Set(Object.keys(dirtyFields));
  const properties = {
    dirtyFields,
    textBodiesBySlide: { [slideId]: { boxes: snapshot.boxes } },
    ...optionalField('textLinks', snapshot.textLinks && { [slideId]: snapshot.textLinks }),
    textPictureAssets: Object.fromEntries(Object.entries(snapshot.textPictureAssets).map(([part, asset]) =>
      [part, { ...asset, slideIds: [slideId] }])),
    pictureFillAssets: snapshot.pictureFillAssets,
  };
  if (snapshot.mediaChanges) writePptxMediaResources(entries, {
    presentation: { slides: [{ id: slideId, elements: [snapshot.copy] }] },
    mediaResourceChanges: { [slideId]: snapshot.mediaChanges },
    mediaAssets: snapshot.mediaAssets,
  });
  for (const change of snapshot.tableEdits) materializeTableEdit(entries, { ...change, slideId });
  const direct = new Map(flattenElements([snapshot.directCopy]).map((element) => [element.id, element]));
  for (const element of flattenElements([snapshot.copy])) {
    materializeElement(entries, properties, { id: slideId }, element, dirtyIds, direct.get(element.id) ?? element);
  }
  const publications: Parameters<typeof applyPptxChartDataEdit>[2] = new Map<{ changes: readonly import('../presentationTypes.js').WorkbookCellChange[]; }, Map<string, Set<string>>>();
  for (const change of snapshot.chartDataEdits) materializeChartEdit(entries, { ...change, slideId }, publications, true);
  for (const change of snapshot.drawingEffectEdits) writePptxDrawingObjectEffect(entries, { ...change, slideId });
}

function materializeChartEdit(entries: Map<string, Uint8Array>, edit: import('../presentationTypes.js').ChartDataEdit, publications: Parameters<typeof applyPptxChartDataEdit>[2], copied: boolean) {
  if (edit.kind === 'chartExtension') return writeChartExtension(entries, edit);
  if (edit.kind === 'presentation.setChartData') applyPptxChartDataEdit(entries, edit, publications, copied);
  else if (edit.kind === 'chartSeriesOrder' || edit.kind === 'chartSeriesSource' || edit.kind === 'insertChartSeries') writePptxChartSeries(entries, edit);
  else writePptxChartAppearance(entries, edit);
}

function materializeSlide(entries: Map<string, Uint8Array>, ast: SlideChangeSnapshot, slide: PresentationSlide, dirtyNodeIds: Set<string>, retiredTransitionParts: Set<string>, bindings?: SlideBindings) {
  const slideNodeId = `pptx:slide:${slide.id}`;
  const fields = new Set(ast.dirtyFields?.[slideNodeId] ?? []);
  if (dirtyNodeIds.has(slideNodeId) && fields.has('hidden')) applyPptxSlideStructureEdit(entries, {
    kind: 'presentation.setSlideHidden', slideId: slide.id, hidden: slide.hidden,
  }, boundSlideContext(entries, slide, bindings));
  if (dirtyNodeIds.has(slideNodeId) && fields.has('showMasterShapes')) applyPptxSlideStructureEdit(entries, {
    kind: 'presentation.setSlideMasterShapes', slideId: slide.id, showMasterShapes: slide.showMasterShapes,
  }, boundSlideContext(entries, slide, bindings));
  if (dirtyNodeIds.has(slideNodeId) && fields.has('layout')) applyPptxSlideStructureEdit(entries, {
    kind: 'presentation.setSlideLayout', slideId: slide.id, ...optionalField('layoutPartPath', slide.layout?.partPath), resetColorMap:fields.has('colorMap'),
  });
  if (dirtyNodeIds.has(slideNodeId) && fields.has('notes')) applyPptxNotesTextEdit(entries, {
    kind: 'presentation.setNotesText', slideId: slide.id, ...optionalField('paragraphs', slide.notes.paragraphs), ...optionalField('paragraphOrigins', slide.notes.paragraphOrigins),
  });
  if (dirtyNodeIds.has(slideNodeId) && fields.has('background')) writePptxSlideBackground(entries, slide, ast.pictureFillAssets);
  if (dirtyNodeIds.has(slideNodeId) && fields.has('transition')) writePptxSlideTransition(entries, slide, retiredTransitionParts);
  if (fields.has('animations')) writePptxTiming(entries, slide);
  const direct = new Map(flattenElements(slide.directElements ?? []).map((element) => [element.id, element]));
  const revisions = new Map<string,number>();
  for (const element of flattenElements(slide.elements)) {
    materializeElement(entries, ast, slide, element, dirtyNodeIds, direct.get(element.id) ?? element, bindings);
    if (element.modificationId !== undefined && ast.dirtyFields?.[`pptx:shape:${slide.id}:${element.id}`]?.includes('modificationId')) {
      revisions.set(element.id, element.modificationId);
    }
  }
  if (revisions.size) writePptxDrawingRevisions(entries, slide.id, revisions);
}

type SlideBindings = Parameters<typeof boundSlideContext>[2];
type ElementState = Pick<PresentationSnapshot, 'dirtyFields' | 'embeddedWorkbookEdits' | 'pictureFillAssets' | 'textLinks' | 'textPictureAssets'>
  & { textBodiesBySlide: Readonly<Record<string, Pick<import('../presentation/presentationModel.js').SlideTextSource, 'boxes'>>>;
    resourcePaths?: readonly string[] };
type DrawingOwner = Pick<PresentationSlide, 'id'> & Partial<Pick<PresentationSlide, 'partPath' | 'relationshipId' | 'models3d'>>;

function requiredChange<T>(value: T | undefined, field: string, id: string): T {
  if (value === undefined) throw new Error('Missing PPTX ' + field + ' change for drawing ' + id);
  return value;
}

function materializeElement(entries: Map<string, Uint8Array>, ast: ElementState, slide: DrawingOwner, element: PresentationDrawing, dirtyNodeIds: Set<string>, direct: PresentationDrawing, bindings?: SlideBindings) {
  const nodeId = `pptx:shape:${slide.id}:${element.id}`;
  if (!dirtyNodeIds.has(nodeId)) return;
  const fields = new Set<string>(ast.dirtyFields?.[nodeId] ?? []);
  if (fields.has('drawingExtensions')) writeDrawingExtensions(entries,slide.id,element.id,requiredChange(element.drawingExtensionChanges, "drawingExtensionChanges", element.id));
  if (fields.has('designMetadata')) writeDesignMetadata(entries,slide.id,element.id,requiredChange(element.designMetadata, "designMetadata", element.id));
  if (fields.has('embeddedWorkbook')) {
    const path = element.embeddedObject?.sourcePartPath;
    const workbook = path && ast.embeddedWorkbookEdits?.[path];
    if (!workbook) throw new Error('Missing PPTX workbook change: ' + element.id);
    publishWorkbook(entries, workbook);
  }
  if (fields.has('nativeTextBody')) {
    const body = ast.textBodiesBySlide[slide.id]?.boxes[element.id];
    if (!body?.syntax) throw new Error('Missing PPTX text markup: ' + element.id);
    writePptxTextBody(entries, slide.id, element.id, body.syntax, ast.textPictureAssets,
      fields.has('mathFallback') ? body.mathFallback : undefined, ast.textLinks?.[slide.id], fields.has('wrapMathShape'),
      fields.has('mathFallback') || fields.has('wrapMathShape') ? undefined :
        boundSlideContext(entries, slide, bindings, element.id, body.syntax));
  }
  if (fields.has('textBody')) applyPptxShapeTextEdit(entries, {
    kind: 'presentation.setShapeText', slideId: slide.id, shapeId: element.id,
    paragraphs: requiredChange(element.textBody, 'text body', element.id).paragraphs,
  }, { validateLocks: false });
  else if (fields.has('textCharacters')) applyPptxShapeTextCharacters(entries, {
    kind: 'presentation.setShapeCharacters', slideId: slide.id, shapeId: element.id, paragraphs: requiredChange(element.textBody, 'text body', element.id).paragraphs,
  }, boundSlideContext(entries, slide, bindings, element.id));
  if (fields.has('name')) applyPptxShapeMetadataEdit(entries, {
    kind: 'presentation.setShapeName', slideId: slide.id, shapeId: element.id, ...optionalField('name', element.name),
  });
  if (fields.has('hidden')) applyPptxShapeMetadataEdit(entries, {
    kind: 'presentation.setShapeHidden', slideId: slide.id, shapeId: element.id, hidden: element.hidden === true,
  });
  if (fields.has('title') || fields.has('description')) applyPptxShapeMetadataEdit(entries, {
    kind: 'presentation.setShapeAltText', slideId: slide.id, shapeId: element.id,
    ...(fields.has('title') ? { title: element.title ?? null } : {}),
    ...(fields.has('description') ? { description: element.description ?? null } : {}),
  });
  if (fields.has('decorative')) applyPptxShapeMetadataEdit(entries, {
    kind: 'presentation.setShapeDecorative', slideId: slide.id, shapeId: element.id, ...optionalField('decorative', element.decorative),
  });
  for (const event of ['click', 'hover'] as const) {
    const field = event === 'click' ? 'clickAction' : 'hoverAction';
    if (fields.has(field)) applyPptxShapeActionEdit(entries, {
      kind: 'presentation.setShapeAction', slideId: slide.id, shapeId: element.id, event, action: element[field] ?? null,
    });
  }
  if (fields.has('resetPlaceholderTransform') && !fields.has('transform')) {
    writePptxPlaceholderTransformReset(entries, slide.id, element.id);
  } else if (fields.has('transform')) applyPptxShapeTransformEdit(entries, omitUndefined({
    kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId: element.id,
    bounds: element.bounds, rotation: element.rotation,
    flipHorizontal: element.flipHorizontal, flipVertical: element.flipVertical,
  }), { validateLocks: false });
  if (fields.has('geometryPreset') || fields.has('geometryAdjustments') || fields.has('geometryPathPoints')) {
    writePptxShapeGeometry(entries, slide.id, element.id, requiredChange(element.geometry, 'geometry', element.id),
      fields.has('geometryAdjustments'), fields.has('geometryPathPoints'), fields.has('geometryPreset'));
  }
  if (fields.has('modelCamera')) {
    const model = slide.models3d?.find(item => item.drawingId === element.id);
    if (!model) throw new Error('Missing camera model for drawing ' + element.id);
    writePptxModelCamera(entries, slide.id, element.id, model);
  }
  if (fields.has('drawing3dMarkup')) writePptxDrawing3d(entries, slide.id, element.id, requiredChange(direct.drawing3dMarkup, 'drawing3dMarkup', element.id));
  if (fields.has('diagramMarkup') && direct.diagramMarkup) writePptxDiagram(entries,slide.id,element.id,direct.diagramMarkup,direct.diagramChangedSlots ?? [],ast.pictureFillAssets,ast.resourcePaths);
  for (const reset of ['theme','fill','line'] as const) {
    if (!fields.has('reset'+reset.charAt(0).toUpperCase()+reset.slice(1)) || fields.has(reset)
        || reset === 'fill' && fields.has('pictureFill')) continue;
    applyPptxShapeStyleEdit(entries, { kind:'presentation.setShapeStyle',slideId:slide.id,shapeId:element.id,reset });
  }
  if (fields.has('pictureFill') && element.fill?.kind === 'image') {
    writePptxShapePictureFill(entries, slide.id, element.id, element.fill, element.fill.partPath ? ast.pictureFillAssets?.[element.fill.partPath] : undefined, fields);
  } else if (fields.has('fill')) applyPptxShapeStyleEdit(entries, {
    kind: 'presentation.setShapeStyle', slideId: slide.id, shapeId: element.id, fill: direct.fill,
  });
  if (fields.has('line')) applyPptxShapeStyleEdit(entries, {
    kind: 'presentation.setShapeStyle', slideId: slide.id, shapeId: element.id, ...optionalField('line', direct.line),
  });
  if (fields.has('locks')) applyPptxShapeMetadataEdit(entries, {
    kind: 'presentation.setShapeLocks', slideId: slide.id, shapeId: element.id, locks: element.locks,
  });
  if (fields.has('crop')) applyPptxImageCropEdit(entries, {
    kind: 'presentation.setImageCrop', slideId: slide.id, shapeId: element.id, crop: element.crop,
  });
  if (fields.has('fillMode')) applyPptxImageFillModeEdit(entries, {
    kind: 'presentation.setImageFillMode', slideId: slide.id, shapeId: element.id, ...optionalField('fillMode', element.fillMode), ...optionalField('tile', element.tile),
  });
  if (fields.has('pictureEffectMarkup')) writePptxPictureEffects(entries, slide.id, element.id, requiredChange(element.pictureEffectMarkup, 'pictureEffectMarkup', element.id));
  if (fields.has('mediaTrim') || fields.has('mediaFade')) applyPptxMediaTrimEdit(entries, {
    kind: 'presentation.setMediaTrim', slideId: slide.id, shapeId: element.id,
    ...(fields.has('mediaTrim') ? { trim: element.mediaTrim ?? null } : {}),
    ...(fields.has('mediaFade') ? { fade: element.mediaFade ?? null } : {}),
  });
  if (fields.has('shapeNarration')) applyPptxMediaNarrationEdit(entries, slide.id, element.id, element.shapeNarration);
  if (fields.has('mediaBookmarks')) applyPptxMediaBookmarksEdit(entries, {
    kind: 'presentation.setMediaBookmarks', slideId: slide.id, shapeId: element.id,
    bookmarks: element.mediaBookmarks ?? [],
  });
}

function materializeTableEdit(entries: Map<string, Uint8Array>, edit: PresentationEdit) {
  if (edit.kind === 'writeTableGrid') writePptxTableGrid(entries, edit);
  else if (edit.kind === 'writeTableCellPaint') writePptxTableCellPaint(entries, edit);
  else if (edit.kind === 'presentation.setTableCellText' || edit.kind === 'presentation.setTableCellCharacters'
    || edit.kind === 'writeTableCellTextRange') applyPptxTableCellTextEdit(entries, edit, writeTextRelationships);
  else if (edit.kind === 'writeTableCellStyle') applyPptxTableCellStyleEdit(entries, edit);
  else if (edit.kind === 'presentation.pasteTableRange') applyPptxTableRangeEdit(entries, edit);
  else if (edit.kind === 'writeTableStyle') applyPptxTableStyleEdit(entries, edit);
  else throw new Error(`Unknown PPTX table writeback: ${edit.kind}`);
}

function materializeCommentEdit(entries: Map<string, Uint8Array>, edit: PresentationEdit) {
  if (edit.kind === 'presentation.addComment') applyPptxAddCommentEdit(entries, edit, {
    ...optionalField('nativeIdentity', edit.nativeIdentity), ...optionalField('authorOnly', edit.authorOnly),
  });
  else if (edit.kind === 'presentation.updateCommentAuthor') applyPptxCommentAuthorEdit(entries, edit);
  else applyPptxCommentEdit(entries, edit);
}

function materializePresentationProperties(entries: Map<string, Uint8Array>, ast: PresentationSnapshot, dirtyNodeIds: Set<string>) {
  if (dirtyNodeIds.has('pptx:presentation:slide-size')) applyPptxSlideSizeEdit(entries, {
    kind: 'presentation.setSlideSize', width: ast.presentation.slideSize.width,
    height: ast.presentation.slideSize.height, type: ast.presentation.slideSizeType,
  });
  const showPropertiesId = 'pptx:presentation:show-properties';
  if (dirtyNodeIds.has(showPropertiesId)) {
    const { penColor, ...settings } = ast.presentation.showProperties;
    applyPptxShowPropertiesEdit(entries, {
      kind: 'presentation.setShowProperties', ...settings, dirty: ast.dirtyFields?.[showPropertiesId] ?? [],
      ...(ast.dirtyFields?.[showPropertiesId]?.includes('penColor') ? { penColor } : {}),
    });
  }
  const viewPropertiesId = 'pptx:presentation:view-properties';
  if (dirtyNodeIds.has(viewPropertiesId)) applyPptxViewPropertiesEdit(entries, {
    kind: 'presentation.setViewProperties', ...ast.presentation.viewProperties,
  }, { ...optionalField('fields', ast.dirtyFields?.[viewPropertiesId]) });
  if (dirtyNodeIds.has(PPTX_PRINT_PROPERTIES_NODE)) {
    if (!ast.presentation.printProperties) throw new Error('Missing edited PPTX print properties');
    writePptxPrintProperties(entries, ast.presentation.printProperties, ast.dirtyFields[PPTX_PRINT_PROPERTIES_NODE] ?? []);
  }
  if (dirtyNodeIds.has(PPTX_DEFAULTS_NODE)) writeDocumentDefaults(entries, ast.presentation, ast.dirtyFields[PPTX_DEFAULTS_NODE] ?? []);
}

function flattenElements(elements: readonly PresentationDrawing[]): PresentationDrawing[] {
  return elements.flatMap((element) => [element, ...flattenElements(element.children ?? [])]);
}

function cloneEntries(entries: OoxmlArchiveEntries) {
  return new Map([...entries].map(([partPath, bytes]) => [partPath, Buffer.from(bytes)]));
}

function assertAst(ast: PresentationSnapshot) {
  if (!ast || ast.kind !== 'pptx.presentation-ast' || !ast.presentation) {
    throw new TypeError('PPTX presentation AST is invalid');
  }
}
