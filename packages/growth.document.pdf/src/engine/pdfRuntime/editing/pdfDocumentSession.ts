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
import type { PdfEditInput } from './pdfDocumentEditor.js';
import { finiteArray, rgb } from './pdfAnnotationCommands.js';
import type { PdfEnvironment } from '../pdfTypes.js';
import { pdfPageAt } from '@mokrew/document/pdf/document/pdfPageTree';
import type { Pdf2DocumentEditCommand, PdfDocumentMutation, PdfPageModel } from '../pdfTypes.js';
import type { PdfDictValue, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { isPdfDict, isPdfName, isPdfRef, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
import { createPdfFreeTextAppearanceStream, pdfFreeTextEntries, pdfFreeTextStyle, validatePdfFreeTextCommand, } from './pdfFreeTextEditing.js';
import { createPdfInkAppearanceStream, pdfInkStyle, validatePdfInkCommand, } from './pdfInkEditing.js';
import { createPdfShapeAnnotationAppearanceStream, PDF_SHAPE_ANNOTATION_TYPES, pdfShapeAnnotationStyle, validatePdfShapeAnnotationCommand, writePdfShapeProperties } from './pdfShapeAnnotationEditing.js';
import { createPdfTextMarkupAppearanceStream, pdfTextMarkupRect, validatePdfTextMarkupOpacity, validatePdfTextMarkupQuadPoints, validatePdfTextMarkupType, } from './pdfTextMarkupEditing.js';
import { encodeFormValue as encodeTextValue, pdfAppendedTextOperations, writePdfAppendedTextFont, writePdfFormFieldValues, } from './pdfTextAppearanceEditing.js';
import { createPdfPageTextStreamEdits, validatePdfReplaceTextCommand, } from './pdfPageTextEditing.js';
import { clonePdfPageForDuplication, validateDuplicatablePdfPage } from './pdfPageDuplication.js';
import { type EditablePage, assertPageCanBeDetached, editablePageTreeContext, materializePdfPageTreeLeafEntries, pdfPageObjectKey as pageObjectKey, pdfSiblingPageOrder, validateCurrentPageNumber, validatePagePosition, validatePdfPageSelection } from './pdfPageSequence.js';
import { createPdfLinkAnnotationEntries, updatePdfLinkAnnotationEntries, validatePdfLinkAnnotationCommand } from './pdfLinkAnnotationEditing.js';
import { validatePageBox, validatePdfTextString, validateRgb } from './pdfEditingValidation.js';
import { isOutlineCommand, validatePdfOutlineCommand, writePdfOutlineCommand } from './pdfOutlineEditing.js';
import { createPdfStampAnnotationAppearanceStream, pdfStampAnnotationStyle, validatePdfStampAnnotationCommand } from './pdfStampAnnotationEditing.js';
import { createPdfNoteAppearance, validatePdfTextAnnotationCommand } from './pdfTextAnnotationEditing.js';
import { planPdfAnnotationMove } from './pdfAnnotationPlacementEditing.js';
import { createPdfCaretAnnotationAppearanceStream, pdfCaretAnnotationStyle, validatePdfCaretAnnotationCommand } from './pdfCaretAnnotationEditing.js';
import { addPdfRedactAnnotation, updatePdfRedactAnnotation, validatePdfRedactAnnotationCommand } from './pdfRedactAnnotationEditing.js';
import { pdfPopupRect, updatePdfPopupAnnotationEntries, validatePdfPopupAnnotationCommand, validatePdfPopupParent } from './pdfPopupAnnotationEditing.js';
import { createPdfReplyAnnotationEntries, requiredPdfAnnotationRef, validatePdfAnnotationStateCommand, validatePdfReplyAnnotationCommand, validatePdfReplyParent } from './pdfReplyAnnotationEditing.js';
import { pdfAnnotationTimestampEntries, updatePdfAnnotationReviewMetadataEntries, validatePdfAnnotationReviewMetadataCommand } from './pdfAnnotationReviewEditing.js';
import { existingPdfAnnotationContext as existingAnnotationContext, validateExistingPdfAnnotationUpdate,
    writablePdfAnnotationContext } from './pdfAnnotationEditingContext.js';
import { pdfDecorationMetadata, pdfDecorationOperations, reflowPdfFolios, replacePdfDecorations, validatePdfDecoration, removePdfDecoration, selectedPdfDecoration } from './pdfPageDecorations.js';
import { buildPdfOutlineFonts } from './pdfOutlineFonts.js';
import { isolatePdfPageOverlayState } from './pdfPageOverlayState.js';
import { validatePdfPageLabelCommand, writePdfPageLabelRanges } from './pdfPageLabelEditing.js';
import { extractPdfFileAttachmentAnnotation } from '../document/pdfAttachmentStructure.js';
import { validatePdfAttachmentCommand, writePdfAttachments } from './pdfAttachmentEditing.js';
import { addPdfEmbeddedMediaAnnotation, validatePdfEmbeddedMediaCommand } from './pdfEmbeddedMediaEditing.js';
import { validatePdfFileAttachmentAnnotationCommand } from './pdfFileAttachmentAnnotationEditing.js';
import { addPdfFileAttachmentAnnotation, updatePdfFileAttachmentAnnotation } from './pdfFileAttachmentAnnotationMutation.js';
import { type PdfSessionOptions, createPdfDocumentSessionClass } from './pdfDocumentSessionLifecycle.js';
import { editPdfDocumentAst } from './pdfDocumentEditor.js';
import { planPdfPageStitch } from './pdfPageStitch.js';
import { planPdfContentTransform, validatePdfContentTransform } from './pdfPageContentTransform.js';
import { stagePdfAuthoredContentDrafts } from './pdfAuthoredContentDraft.js';
import { appendPdfPageContent, resolvePdfArray as resolveArray, resolvedPdfDict as resolvedDict, samePdfRef as sameRef, setPdfNormalAppearance } from './pdfSessionMutationValues.js';
import { maxPdfObjectNumber as maxObjectNumber, pdfDict as dict, pdfName as name, pdfRef as ref, pdfStream as stream } from '@mokrew/document/pdf/syntax/pdfObjectValues';
import { collectPdfNamedDestinationContexts } from '../document/pdfDestinationStructure.js';
import { isDestinationCommand, validatePdfNamedDestinationCommand, writePdfNamedDestinations } from './pdfNamedDestinationEditing.js';
import { addPdfImageObjects, pdfImportedImage, applyPdfPageImageCommand, appendPdfPageImageContent } from './pdfImageReplacement.js';
import { type Background, type Watermark, validatePdfPageSurfaceCommand, writePdfPageSurfaces } from './pdfPageSurfaceEditing.js';
import { planPdfDeleteVectorPath, planPdfVectorGroup, planPdfVectorMove, planPdfTransformVectorShape, planPdfVectorOrder, planPdfVectorOutline, planPdfVectorVertices, validatePdfVectorShape, writePdfPageVectors } from './pdfPageVectorEditing.js';
import { planPdfImageDefinition } from './pdfImageDefinition.js';
import { planPdfFormTextReplacement, planPdfNestedImageReplacement, planPdfAddReusableForm, planPdfDeleteFormInstance, planPdfTransformFormInstance, planPdfDetachFormInstance, planPdfPlaceReusableForm, planPdfSetFormInstanceFill } from './pdfFormObjectEditing.js';
import { pdfSignatureAppearancePlan, writePdfSignatureAppearance } from './pdfSignatureAppearance.js';
import { isImageCommand, validatePdfImageEditCommand, writePdfImageOccurrenceCommands } from './pdfImagePlacementEditing.js';
import { pdfViewerPreferencesValues, validatePdfViewerPreferencesCommand, writePdfViewerPreferences } from './pdfViewerPreferencesEditing.js';
import { pdfOpenViewDestination, pdfOpenViewZoom, pdfPagePresentationValues, writePdfPagePresentation } from './pdfPresentationEditing.js';
import { planPdfContentTag } from './pdfPageTagEditing.js';
import { planPdfPageImport } from './pdfPageImport.js';
import { planPdfTextStyle } from './pdfTextStyleEditing.js';
import { planPdfTextBlockGeometry, validatePdfTextBlockGeometry } from './pdfTextBlockGeometry.js';
import { isPdfStructureMutation, planPdfStructureMutation } from './pdfStructureEditing.js';
import { type DocumentPartRange, planPdfDocumentPartRanges, writePdfDocumentPartRanges } from './pdfDocumentPartEditing.js';
import { pdfInfoXmpChanges, validatePdfCatalogMetadataCommand, validatePdfMetadataCommand, writePdfCatalogMetadata, writePdfMetadata } from './pdfMetadataEditing.js';
import type { FormChange } from './pdfFormEditingValues.js';
import { applyPdfFormCommandValues, applyPdfStandardCalculations, validatePdfFormCommand } from './pdfFormEditing.js';
import { createPdfOptionalContentMutation, isPdfOptionalContentCommand, validatePdfOptionalContentCommand } from './pdfOptionalContentEditing.js';
import { validPdfPageTabs } from '../document/pdfPageFields.js';
import { type TabOrder, validatePdfTabOrder, writePdfTabOrder } from './pdfTabOrderEditing.js';
import { createPdfDocumentAst, createPdfAuthoredContentStreamAst } from '../document/pdfDocumentAst.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { validatePdfFormDefinition, writePdfFormDefinition } from './pdfFormDefinitionEditing.js';
import { validatePdfFormFieldCreation, validatePdfFormFieldDuplicate, writePdfFormFieldCreation, writePdfFormFieldDuplicate } from './pdfFormFieldCreation.js';
import { planPdfFormImport } from './pdfFormInterchange.js';
import { planPdfFormAction } from './pdfFormActionEditing.js';
import { isPdfFlattenCommand, planPdfFlatten, writePdfFlatten } from './pdfFlattenEditing.js';
import { buildPdfAnnotationImport } from './pdfAnnotationInterchange.js';
import { buildPdfOcrLayers, planPdfOcrBlockEdit, planPdfOcrLayers } from './pdfOcrTextLayer.js';
import { buildPdfContentsPage } from './pdfContentsPages.js';
import { planPdfRequirementPenalty } from './pdfRequirementEditing.js';
import { planPdfAttachmentCollectionValues, planPdfAttachmentThumbnail, planPdfCollectionFolderThumbnail,
    planPdfCollectionFolderValues } from './pdfAttachmentPresentationEditing.js';
import { planPdfLegacyProcessCurve, planPdfProcessScreenDefault, planPdfProcessScreenOrigin } from './pdfProcessScreenEditing.js';
import { planPdfModelMeasurementCaption } from './pdfModelMeasurementEditing.js';
import { planPdfModelAnimationSpeed } from './pdfModelAnimationEditing.js';
import { planPdfClassic3dNodeVisibility, planPdfClassic3dPlacement, planPdfRichMediaInitialView } from './pdfRichMediaViewEditing.js';
import { removePageStructures } from './pdfPageStructureProjection.js';
import { supportsPdfAnnotationPath } from '../document/pdfAnnotationPath.js';

export const Pdf2DocumentSession = createPdfDocumentSessionClass({
    buildMutation: buildPdfMutation,
    validateCommand: validatePdfCommand,
});

type PlannedMutation = ReturnType<import('./pdfDocumentEditor.js').PdfMutationBuilder>;

function planGraphicObject(model: PdfDocumentModel, command: Pdf2DocumentEditCommand): PlannedMutation | undefined {
    switch (command.kind) {
        case 'pdf.stitchPages': return planPdfPageStitch(model, command);
        case 'pdf.replaceImageDefinition': return planPdfImageDefinition(model, command);
        case 'pdf.addReusableForm': return planPdfAddReusableForm(model, command);
        case 'pdf.placeReusableForm': return planPdfPlaceReusableForm(model, command);
        case 'pdf.detachFormInstance': return planPdfDetachFormInstance(model, command);
        case 'pdf.deleteFormInstance': return planPdfDeleteFormInstance(model, command);
        case 'pdf.deleteVectorPath': return planPdfDeleteVectorPath(model, command);
        case 'pdf.setFormInstanceFill': return planPdfSetFormInstanceFill(model, command);
        case 'pdf.setVectorOutline': return planPdfVectorOutline(model, command);
        case 'pdf.setVectorVertices': return planPdfVectorVertices(model, command);
        case 'pdf.orderVectorShape': return planPdfVectorOrder(model, command);
        case 'pdf.moveVectorShape': return planPdfVectorMove(model, command);
        case 'pdf.transformFormInstance': return planPdfTransformFormInstance(model, command);
        case 'pdf.transformVectorShape': return planPdfTransformVectorShape(model, command);
        case 'pdf.groupVectorShapes': return planPdfVectorGroup(model, command);
        case 'pdf.ungroupVectorShapes': return planPdfVectorGroup(model, command);
        case 'pdf.useDefaultProcessScreen': return planPdfProcessScreenDefault(model, command);
        case 'pdf.setProcessScreenOrigin': return planPdfProcessScreenOrigin(model, command);
        case 'pdf.setLegacyProcessCurve': return planPdfLegacyProcessCurve(model, command);
        default: return undefined;
    }
}

export function createPdf2DocumentSession(filePath: string, input: Uint8Array, options: PdfSessionOptions = {}): InstanceType<typeof Pdf2DocumentSession> {
    return new Pdf2DocumentSession(filePath, Buffer.from(input), options);
}

export function openPdf2CertifiedAnnotationSession(filePath: string, input: Uint8Array, options: PdfSessionOptions = {}) {
    return Pdf2DocumentSession.openCertified(filePath,input,options,true);
}

export function openPdf2CertifiedSession(filePath: string, input: Uint8Array, options: PdfSessionOptions = {}) {
    return Pdf2DocumentSession.openCertified(filePath,input,options);
}

export function openPdf2CertificateProtectedSession(filePath: string, input: Uint8Array, identity: { bundle: Uint8Array; password: string; }, options: PdfSessionOptions = {}) {
    return Pdf2DocumentSession.openCertificateProtected(filePath, input, identity, options);
}

export function previewPdfDocumentCommand(model: PdfDocumentModel, command: PdfEditInput) {
    const ast = createPdfDocumentAst(model, { repairPageTree:false });
    return previewPdfDocumentAstCommand(ast, command).model;
}

export function previewPdfDocumentAstCommand(ast: import('../document/pdfDocumentAst.js').PdfDocumentAst, command: PdfEditInput, environmentBonds?: PdfEnvironment) {
    return editPdfDocumentAst(ast, command, { ...optionalField('environmentBonds', environmentBonds), validateCommand: validatePdfCommand,
        buildMutation:(model,commands)=>buildPdfMutation(model,commands,environmentBonds) }).ast;
}

// A replacement suggestion has two real annotations. Only bind the precise
// same-page Caret/StrikeOut pair. Ordinary replies still block deletion.
type Annotation = ReturnType<typeof existingAnnotationContext>;
function suggestionGroup(model: PdfDocumentModel, page: PdfPageModel, annotation: Annotation) {
    const entries = annotation.entries;
    const is = (value: PdfValue | undefined, name: string) => isPdfName(value) && value.value === name;
    const strike = (item: Record<string, PdfValue> | undefined) =>
        is(item?.Subtype, 'StrikeOut') && is(item?.IT, 'StrikeOutTextEdit') && is(item?.RT, 'Group');
    const parent = strike(entries) ? entries.IRT : annotation.ref;
    const isCaret = (item: Record<string, PdfValue> | undefined) => is(item?.Subtype, 'Caret') && is(item?.IT, 'Replace');
    if (!isPdfRef(parent) || !isCaret(resolvedDict(model, parent)?.entries)) return [annotation];
    const refs = resolveArray(model, page.dict.entries.Annots).filter(isPdfRef);
    if (!refs.some(value => sameRef(value, parent))) return [annotation];
    const children = refs.filter(value => {
        const child = resolvedDict(model, value)?.entries;
        return strike(child) && sameRef(child?.IRT, parent);
    });
    if (children.length !== 1) throw new Error('替换批注的关联标记不完整，无法安全删除。');
    return [parent, ...children].map(value => writablePdfAnnotationContext(model, page, {
        kind:'pdf.deleteAnnotation', annotationId:value.objectNumber + ':' + value.generationNumber,
    }));
}

// Bind only reciprocal, same-page popup pairs. Every live inbound edge must be
// either a page-list entry or an exact relationship we remove in this edit.
function deletionGroup(model: PdfDocumentModel, page: PdfPageModel, annotation: Annotation) {
    const pageKey = pageObjectKey(page);
    const list = page.dict.entries.Annots;
    const indirect = isPdfRef(list);
    const keyOf = (value: PdfRefValue) => objectKey(value.objectNumber, value.generationNumber);
    const owner = indirect ? keyOf(list) : pageKey;
    const incoming = (key: string) => model.objectReferences.incoming.get(key) ?? [];
    const blocked = () => { throw new Error('PDF annotation deletion is blocked because the annotation has references outside its page'); };
    // An incremental save keeps the old reply and its reciprocal popup
    // in xref even after both leave Annots. Only ignore references from an
    // island with no path back to the live page or any trailer entry.
    const detached = new Set<string>();
    function liveSource(key: string | null) {
        if (key === null || key === owner || key === pageKey) return true;
        if (detached.has(key)) return false;
        const sources = new Set([key]);
        for (const source of sources) {
            for (const {fromKey} of incoming(source)) {
                if (fromKey === null || fromKey === owner || fromKey === pageKey) return true;
                if (!detached.has(fromKey)) sources.add(fromKey);
            }
        }
        for (const source of sources) detached.add(source);
        return false;
    }
    if (indirect && incoming(owner).some(edge => (edge.fromKey !== pageKey ||
        edge.path.length !== 1 || edge.path[0] !== 'Annots') && liveSource(edge.fromKey))) blocked();
    const writable = (value: PdfRefValue) => writablePdfAnnotationContext(model, page, {
        kind:'pdf.deleteAnnotation', annotationId:value.objectNumber + ':' + value.generationNumber,
    });
    const members = suggestionGroup(model, page, annotation);
    const links = new Map<string, {fromKey: string; field: string}[]>();
    const link = (from: Annotation, field: string, to: Annotation) => {
        const edges = links.get(to.key) ?? [];
        edges.push({ fromKey: from.key, field });
        links.set(to.key, edges);
    };
    if (members.length === 2 && members[1] && members[0]) link(members[1], 'IRT', members[0]);
    for (const parent of [...members]) {
        const entries = parent.entries;
        if (isPdfName(entries.Subtype) && entries.Subtype.value === 'Popup') {
            // Selecting just the window preserves the annotation and clears
            // its /Popup pointer. The parent must allow that change.
            if (isPdfRef(entries.Parent)) {
                const source = writable(entries.Parent);
                if (sameRef(source.entries.Popup, parent.ref)) link(source, 'Popup', parent);
            }
            continue;
        }
        if (entries.Popup == null) continue;
        if (!isPdfRef(entries.Popup)) return blocked();
        const popup = writable(entries.Popup);
        const window = popup.entries;
        if (!isPdfName(window.Subtype) || window.Subtype.value !== 'Popup' || !sameRef(window.Parent, parent.ref)
            || members.some(item => item.key === popup.key)) blocked();
        members.push(popup);
        link(parent, 'Popup', popup);
        link(popup, 'Parent', parent);
    }
    for (const member of members) {
        const location = member.entries.P;
        if (location != null && (!page.pageRef || !sameRef(location, page.pageRef))) blocked();
        let occurrences = 0;
        for (const edge of incoming(member.key)) {
            const { fromKey, path } = edge;
            if (fromKey === owner && (indirect ? path.length === 1 : path.length === 2 && path[0] === 'Annots')
                && /^\d+$/u.test(path.at(-1) ?? '')) {
                occurrences++;
                continue;
            }
            if ((path.length !== 1 || !links.get(member.key)?.some(link =>
                link.fromKey === fromKey && link.field === path[0])) && liveSource(fromKey)) blocked();
        }
        if (occurrences !== 1) blocked();
    }
    return members;
}

function isTextStyleCommand(command: Pdf2DocumentEditCommand) {
    return command.kind === 'pdf.setTextStyle' || command.kind === 'pdf.replaceTextWithFont'
        || command.kind === 'pdf.reflowTextBlock' || command.kind === 'pdf.clearTextStyle';
}

function validatePdfCommand(model: PdfDocumentModel, command: Pdf2DocumentEditCommand): void {
    if (!command || typeof command.kind !== 'string') {
        throw new TypeError('PDF edit command requires a kind');
    }
    if (command.kind==='pdf.replaceImageOccurrence' && command.target?.nested) {
        planPdfNestedImageReplacement(model,command);
        return;
    }
    if (planGraphicObject(model, command)) return;
    if (command.kind === 'pdf.setAttachmentCollectionValues') {
        planPdfAttachmentCollectionValues(model, command);
        return;
    }
    if (command.kind === 'pdf.setAttachmentThumbnail') {
        planPdfAttachmentThumbnail(model, command);
        return;
    }
    if (command.kind === 'pdf.setCollectionFolderValues') {
        planPdfCollectionFolderValues(model,command);
        return;
    }
    if (command.kind === 'pdf.setCollectionFolderThumbnail') {
        planPdfCollectionFolderThumbnail(model,command);
        return;
    }
    if (command.kind === 'pdf.setRequirementPenalty') {
        planPdfRequirementPenalty(model,command);
        return;
    }
    if (command.kind === 'pdf.setModelMeasurementCaption') {
        planPdfModelMeasurementCaption(model,command);
        return;
    }
    if (command.kind === 'pdf.setModelAnimationSpeed') {
        planPdfModelAnimationSpeed(model,command);
        return;
    }
    if (command.kind === 'pdf.setRichMediaInitialView') {
        planPdfRichMediaInitialView(model,command);
        return;
    }
    if (command.kind === 'pdf.setClassic3dPlacement') {
        planPdfClassic3dPlacement(model,command);
        return;
    }
    if (command.kind === 'pdf.setClassic3dNodeVisibility') {
        planPdfClassic3dNodeVisibility(model,command);
        return;
    }
    if (command.kind === 'pdf.importPages') {
        planPdfPageImport(model,command);
        return;
    }
    // The typography planner validates and constructs the mutation in one pass.
    // A second pass here would measure text without the session's font resources.
    if (isTextStyleCommand(command)) return;
    if (command.kind === 'pdf.setTextBlockGeometry') {
        validatePdfTextBlockGeometry(command);
        return;
    }
    if (command.kind === 'pdf.setMetadata') {
        validatePdfMetadataCommand(command, validatePdfTextString);
        return;
    }
    if (command.kind === 'pdf.tagContent') {
        planPdfContentTag(model, command);
        return;
    }
    if (isPdfStructureMutation(command)) {
        planPdfStructureMutation(model, command);
        return;
    }
    if (command.kind === 'pdf.setDocumentPartRanges') {
        planPdfDocumentPartRanges(model, command.ranges);
        return;
    }
    if (command.kind === 'pdf.setCatalogMetadata') {
        validatePdfCatalogMetadataCommand(command);
        return;
    }
    if (command.kind === 'pdf.setViewerPreferences') {
        validatePdfViewerPreferencesCommand(command);
        return;
    }
    if (isPdfOptionalContentCommand(command)) {
        validatePdfOptionalContentCommand(model, command);
        return;
    }
    if (command.kind === 'pdf.addAttachment' || command.kind === 'pdf.updateAttachment' || command.kind === 'pdf.deleteAttachment') {
        validatePdfAttachmentCommand(model, command);
        return;
    }
    if (isDestinationCommand(command)) {
        validatePdfNamedDestinationCommand(model, command);
        return;
    }
    if (command.kind === 'pdf.setFormFieldValue' || command.kind === 'pdf.resetForm' || command.kind === 'pdf.executeFormAction') {
        validatePdfFormCommand(model, command);
        return;
    }
    if (command.kind === 'pdf.setSignatureAppearance') {
        pdfSignatureAppearancePlan(model, command);
        return;
    }

    if (command.kind === 'pdf.updateFormField') {
        validatePdfFormDefinition(model, command);
        return;
    }
    if (command.kind === 'pdf.importFormData') {
        planPdfFormImport(model, command);
        return;
    }
    if (command.kind === 'pdf.importAnnotations') {
        if (typeof command.dataBase64 !== 'string' || !command.dataBase64) throw new TypeError('An XFDF annotation file is required');
        return;
    }
    if (command.kind === 'pdf.writeOcrTextLayer' || command.kind === 'pdf.writeOcrEditableBlocks') {
        planPdfOcrLayers(model, command);
        return;
    }
    if (command.kind === 'pdf.editOcrBlock') {
        planPdfOcrBlockEdit(model, command);
        return;
    }
    if (command.kind === 'pdf.setFormAction') {
        planPdfFormAction(model, command);
        return;
    }
    if (isPdfFlattenCommand(command)) {
        planPdfFlatten(model, command);
        return;
    }
    if (isOutlineCommand(command)) {
        const currentModel = model;
        const pages = currentModel.getPages();
        validatePdfOutlineCommand(currentModel, command, pages.length, validateCurrentPageNumber);
        return;
    }
    if (command.kind === 'pdf.writeContentsPage') {
        buildPdfContentsPage(model,command);
        return;
    }
    const originalPages = model.getPages();
    const pageCount = originalPages.length;
    if (command.kind === 'pdf.insertBlankPage') {
        const currentModel = model;
        editablePageTreeContext(currentModel, currentModel.getPages());
        validatePagePosition(command.position, pageCount + 1, 'insert');
        if (!Number.isFinite(command.width) || command.width <= 0) throw new RangeError('PDF blank page width must be positive');
        if (!Number.isFinite(command.height) || command.height <= 0) throw new RangeError('PDF blank page height must be positive');
        return;
    }
    if (command.kind === 'pdf.duplicatePage') {
        validateCurrentPageNumber(command.pageNumber, pageCount);
        validatePagePosition(command.position, pageCount + 1, 'duplicate');
        if (command.preserveSourceLabel !== undefined && typeof command.preserveSourceLabel !== 'boolean')
            throw new TypeError('保留来源页标签选项必须为布尔值。');
        const currentModel = model;
        const currentPages = currentModel.getPages();
        editablePageTreeContext(currentModel, currentPages);
        validateDuplicatablePdfPage(currentModel, pdfPageAt(currentPages, command.pageNumber));
        return;
    }
    if (command.kind === 'pdf.keepPages') {
        const currentModel = model;
        const currentPages = currentModel.getPages();
        validatePdfPageSelection(command.pageNumbers, currentPages.length);
        const pageTree = editablePageTreeContext(currentModel, currentPages);
        const selected = new Set(command.pageNumbers);
        currentPages.forEach((page, index: number) => {
            if (!selected.has(index + 1)) assertPageCanBeDetached(currentModel, pageTree, page);
        });
        return;
    }
    validateCurrentPageNumber('pageNumber' in command ? command.pageNumber : undefined, pageCount);
    if (command.kind==='pdf.removePageWatermark'||command.kind==='pdf.removePageDecoration') {
        selectedPdfDecoration(model,pdfPageAt(model.getPages(), command.pageNumber),command);
        return;
    }
    if (command.kind === 'pdf.transformPageContent') return validatePdfContentTransform(command);
    if (command.kind === 'pdf.addVectorShape') {
        validatePdfVectorShape(command);
        return;
    }
    if (command.kind === 'pdf.setPageBackground' || command.kind === 'pdf.addImageWatermark') {
        const last = command.lastPage ?? command.pageNumber;
        validateCurrentPageNumber(last, pageCount);
        if (last < command.pageNumber) throw new RangeError('PDF decoration range is reversed');
        validatePdfPageSurfaceCommand(command);
        return;
    }
    if (command.kind === 'pdf.moveAnnotation') {
        planPdfAnnotationMove(model, pdfPageAt(originalPages, command.pageNumber), command);
        return;
    }
    if (command.kind === 'pdf.addFormField') {
        validatePdfFormFieldCreation(model, pdfPageAt(originalPages, command.pageNumber), command);
        return;
    }
    if (command.kind === 'pdf.duplicateFormField') {
        validatePdfFormFieldDuplicate(model,pdfPageAt(originalPages, command.pageNumber),command);
        return;
    }
    if (command.kind === 'pdf.setPageTabOrder') {
        validatePdfTabOrder(model, pdfPageAt(originalPages, command.pageNumber), command);
        return;
    }
    if (command.kind === 'pdf.setPagePresentation') {
        pdfPagePresentationValues(command);
        return;
    }
    if (command.kind === 'pdf.setOpenView') {
        pdfOpenViewZoom(command);
        return;
    }
    if (command.kind === 'pdf.setPageLabelRange' || command.kind === 'pdf.deletePageLabelRange') {
        validatePdfPageLabelCommand(command);
        return;
    }
    if (command.kind === 'pdf.replaceText') {
        validatePdfReplaceTextCommand(command);
        return;
    }
    if (command.kind==='pdf.replaceImage' || command.kind==='pdf.addImage' || isImageCommand(command)) {
        const currentModel = model;
        const page = pdfPageAt(currentModel.getPages(), command.pageNumber);
        validatePdfImageEditCommand(currentModel, page, command);
        return;
    }
    if (command.kind === 'pdf.deletePage') {
        if (pageCount <= 1) throw new Error('PDF page deletion must retain at least one page');
        const currentModel = model;
        const currentPages = currentModel.getPages();
        const pageTree = editablePageTreeContext(currentModel, currentPages);
        assertPageCanBeDetached(currentModel, pageTree, pdfPageAt(currentPages, command.pageNumber));
        return;
    }
    if (command.kind === 'pdf.movePage') {
        const currentModel = model;
        editablePageTreeContext(currentModel, currentModel.getPages());
        validatePagePosition(command.position, pageCount, 'move');
        return;
    }
    if (command.kind === 'pdf.updateLinkAnnotation') {
        const currentModel = model;
        const currentPages = originalPages;
        const page = pdfPageAt(currentPages, command.pageNumber);
        const annotation = writablePdfAnnotationContext(model, page, command);
        if (!isPdfName(annotation.entries.Subtype)
            || annotation.entries.Subtype.value !== 'Link') {
            throw new Error('PDF Link update requires a Link annotation');
        }
        validatePdfLinkAnnotationCommand(command, {
            pageCount: currentPages.length,
            update: true,
            namedDestinationNames: new Set(collectPdfNamedDestinationContexts(currentModel).flatMap(({ name }) => name===undefined ? [] : [name])),
        });
        return;
    }
    if (command.kind === 'pdf.updateStampAnnotation') {
        const page = pdfPageAt(originalPages, command.pageNumber);
        validateExistingPdfAnnotationUpdate(model, page, command, 'Stamp', validatePdfStampAnnotationCommand); return;
    }
    if (command.kind === 'pdf.updateCaretAnnotation') {
        const page = pdfPageAt(originalPages, command.pageNumber);
        validateExistingPdfAnnotationUpdate(model, page, command, 'Caret', validatePdfCaretAnnotationCommand); return;
    }
    if (command.kind === 'pdf.updateRedactAnnotation') {
        const page = pdfPageAt(originalPages, command.pageNumber);
        validateExistingPdfAnnotationUpdate(model, page, command, 'Redact', validatePdfRedactAnnotationCommand); return;
    }
    if (command.kind === 'pdf.updatePopupAnnotation') {
        const page = pdfPageAt(originalPages, command.pageNumber);
        validateExistingPdfAnnotationUpdate(model, page, command, 'Popup', validatePdfPopupAnnotationCommand); return;
    }
    if (command.kind === 'pdf.updateFileAttachmentAnnotation') {
        const currentModel = model;
        const page = pdfPageAt(currentModel.getPages(), command.pageNumber);
        const annotation = writablePdfAnnotationContext(currentModel, page, command);
        if (!isPdfName(annotation.entries.Subtype)
            || annotation.entries.Subtype.value !== 'FileAttachment') {
            throw new Error('PDF FileAttachment update requires a FileAttachment annotation');
        }
        if (!extractPdfFileAttachmentAnnotation(currentModel, annotation.entries.FS, command.annotationId)) {
            throw new Error('PDF FileAttachment annotation has no readable embedded file specification');
        }
        validatePdfFileAttachmentAnnotationCommand(command, { update: true });
        return;
    }
    if (command.kind === 'pdf.setAnnotationState') {
        const page = pdfPageAt(originalPages, command.pageNumber);
        const annotation = writablePdfAnnotationContext(model, page, command);
        validatePdfAnnotationStateCommand(command, annotation.entries);
        return;
    }
    if (command.kind === 'pdf.updateAnnotationReviewMetadata') {
        const page = pdfPageAt(originalPages, command.pageNumber);
        const annotation = writablePdfAnnotationContext(model, page, command);
        validatePdfAnnotationReviewMetadataCommand(command, annotation.entries);
        return;
    }
    if (command.kind === 'pdf.setAnnotationFlags') {
        const page = pdfPageAt(originalPages, command.pageNumber);
        writablePdfAnnotationContext(model, page, command);
        if (!Number.isSafeInteger(command.flags) || command.flags < 0 || command.flags > 1023) {
            throw new RangeError('PDF annotation flags must be an integer bit mask from 0 through 1023');
        }
        return;
    }
    if (command.kind === 'pdf.updateTextAnnotation' || command.kind === 'pdf.deleteAnnotation') {
        const currentPages = originalPages;
        const page = pdfPageAt(currentPages, command.pageNumber);
        const annotation = writablePdfAnnotationContext(model, page, command);
        if (command.kind === 'pdf.deleteAnnotation') {
            deletionGroup(model, page, annotation);
            return;
        }
        if (!isPdfName(annotation.entries.Subtype)
            || annotation.entries.Subtype.value !== 'Text') {
            throw new Error('PDF annotation update currently supports Text annotations only');
        }
        validatePdfTextAnnotationCommand(command, { update: true });
        return;
    }
    if (command.kind === 'pdf.updateTextMarkupAnnotation') {
        const currentPages = model.getPages();
        const page = pdfPageAt(currentPages, command.pageNumber);
        const annotation = writablePdfAnnotationContext(model, page, command);
        if (!isPdfName(annotation.entries.Subtype)
            || !['Highlight', 'Underline', 'StrikeOut', 'Squiggly'].includes(annotation.entries.Subtype.value)) {
            throw new Error('PDF text-markup update requires a Highlight, Underline, StrikeOut, or Squiggly annotation');
        }
        if (command.quadPoints === undefined && command.text === undefined
            && command.color === undefined && command.opacity === undefined) {
            throw new TypeError('PDF text-markup update must change quadPoints, text, color, or opacity');
        }
        if (command.quadPoints !== undefined) validatePdfTextMarkupQuadPoints(command.quadPoints);
        if (command.text !== undefined) {
            if (typeof command.text !== 'string') throw new TypeError('PDF text-markup text must be a string');
            validatePdfTextString(command.text);
        }
        if (command.color !== undefined) validateRgb(command.color);
        if (command.opacity !== undefined) validatePdfTextMarkupOpacity(command.opacity);
        return;
    }
    if (command.kind === 'pdf.updateFreeTextAnnotation') {
        const page = pdfPageAt(model.getPages(), command.pageNumber);
        const annotation = writablePdfAnnotationContext(model, page, command);
        if (!isPdfName(annotation.entries.Subtype) || annotation.entries.Subtype.value !== 'FreeText') throw new Error('PDF FreeText update requires a FreeText annotation');
        validatePdfFreeTextCommand(command, { update: true });
        return;
    }
    if (command.kind === 'pdf.updateInkAnnotation') {
        const page = pdfPageAt(model.getPages(), command.pageNumber);
        const annotation = writablePdfAnnotationContext(model, page, command);
        if (!isPdfName(annotation.entries.Subtype) || annotation.entries.Subtype.value !== 'Ink') throw new Error('PDF Ink update requires an Ink annotation');
        validatePdfInkCommand(command, { update: true });
        if (command.text !== undefined) validatePdfTextString(command.text);
        return;
    }
    if (command.kind === 'pdf.updateShapeAnnotation') {
        const page = pdfPageAt(model.getPages(), command.pageNumber);
        const annotation = writablePdfAnnotationContext(model, page, command);
        const subtype = isPdfName(annotation.entries.Subtype) ? annotation.entries.Subtype.value : undefined;
        if (!subtype || !PDF_SHAPE_ANNOTATION_TYPES.includes(subtype)) throw new Error(`PDF shape update requires a ${PDF_SHAPE_ANNOTATION_TYPES.join(', ')}, annotation`);
        validatePdfShapeAnnotationCommand({ ...command, shapeType: subtype }, { update: true });
        if (command.text !== undefined) validatePdfTextString(command.text);
        return;
    }
    if (command.kind === 'pdf.setPageGeometry') {
        if (command.rotation === undefined && command.mediaBox === undefined && command.cropBox === undefined
            && command.bleedBox === undefined && command.trimBox === undefined && command.artBox === undefined
            && command.userUnit === undefined) {
            throw new TypeError('PDF page geometry edit must include rotation or a page boundary');
        }
        if (command.rotation !== undefined && ![0, 90, 180, 270].includes(command.rotation)) {
            throw new RangeError('PDF page rotation must be 0, 90, 180, or 270 degrees');
        }
        if (command.mediaBox !== undefined) validatePageBox(command.mediaBox, 'mediaBox');
        if (command.cropBox !== undefined) validatePageBox(command.cropBox, 'cropBox');
        if (command.bleedBox !== undefined) validatePageBox(command.bleedBox, 'bleedBox');
        if (command.trimBox !== undefined) validatePageBox(command.trimBox, 'trimBox');
        if (command.artBox !== undefined) validatePageBox(command.artBox, 'artBox');
        if (command.userUnit !== undefined && (!Number.isFinite(command.userUnit) || command.userUnit <= 0)) {
            throw new RangeError('PDF page UserUnit must be a positive number');
        }
        return;
    }
    if (command.kind === 'pdf.appendText') {
        if(command.decoration!==undefined) validatePdfDecoration(command);
        for (const [property, value] of Object.entries({ x: command.x, y: command.y })) {
            if (!Number.isFinite(value)) throw new TypeError(`PDF appended text ${property} must be finite`);
        }
        if (typeof command.text !== 'string' || command.text.length === 0) {
            throw new TypeError('PDF appended text must not be empty');
        }
        if (command.decoration?.role==='watermark' && (command.boxWidth!==undefined||command.boxHeight!==undefined))
            throw new Error('文字水印只允许单行内容。');
        if (!/^[\u0000-\u00ff]*$/u.test(command.text) && !(command.decoration?.role==='watermark'&&command.watermarkGlyphs)) {
            throw new Error('PDF appended text outside Latin-1 requires an explicit embedded font');
        }
        if (command.fontSize !== undefined && (!Number.isFinite(command.fontSize) || command.fontSize <= 0)) {
            throw new RangeError('PDF appended text fontSize must be positive');
        }
        if ([command.boxWidth,command.boxHeight].some(value=>value!==undefined && (!Number.isFinite(value) || value<1 || value>14400))) {
            throw new RangeError('PDF 文字框的尺寸无效。');
        }
        if (command.rotationDegrees !== undefined && (!Number.isFinite(command.rotationDegrees)
            || Math.abs(command.rotationDegrees) > 360)) {
            throw new RangeError('PDF text rotation must be between -360 and 360 degrees');
        }
        if (command.opacity !== undefined && (!Number.isFinite(command.opacity) || command.opacity<=0 || command.opacity>1)) {
            throw new RangeError('PDF text opacity must be greater than 0 and at most 1');
        }
        if (command.color !== undefined) validateRgb(command.color);
        return;
    }
    if (command.kind === 'pdf.addTextAnnotation') {
        validatePdfTextAnnotationCommand(command);
        return;
    }
    if (command.kind === 'pdf.addReplyAnnotation') {
        validatePdfReplyAnnotationCommand(command);
        const currentModel = model;
        const page = pdfPageAt(currentModel.getPages(), command.pageNumber);
        validatePdfReplyParent(existingAnnotationContext(currentModel, page, command.parentAnnotationId).entries);
        return;
    }
    if (command.kind === 'pdf.addLinkAnnotation') {
        const currentModel = model;
        validatePdfLinkAnnotationCommand(command, {
            pageCount,
            namedDestinationNames: new Set(collectPdfNamedDestinationContexts(currentModel).flatMap(({ name }) => name===undefined ? [] : [name])),
        });
        return;
    }
    if (command.kind === 'pdf.addStampAnnotation') {
        validatePdfStampAnnotationCommand(command);
        return;
    }
    if (command.kind === 'pdf.addCaretAnnotation') {
        validatePdfCaretAnnotationCommand(command);
        if (command.replacementQuads !== undefined) {
            validatePdfTextMarkupQuadPoints(command.replacementQuads);
            if (!command.text?.trim()) throw new TypeError('请输入建议替换的文字。');
        }
        return;
    }
    if (command.kind === 'pdf.addRedactAnnotation') { validatePdfRedactAnnotationCommand(command); return; }
    if (command.kind === 'pdf.addPopupAnnotation') {
        validatePdfPopupAnnotationCommand(command);
        const currentModel = model;
        const page = pdfPageAt(currentModel.getPages(), command.pageNumber);
        validatePdfPopupParent(existingAnnotationContext(currentModel, page, command.parentAnnotationId).entries);
        return;
    }
    if (command.kind === 'pdf.addFileAttachmentAnnotation') {
        validatePdfFileAttachmentAnnotationCommand(command);
        return;
    }
    if (command.kind === 'pdf.addEmbeddedMedia') {
        validatePdfEmbeddedMediaCommand(command);
        return;
    }
    if (command.kind === 'pdf.addTextMarkupAnnotation') {
        validatePdfTextMarkupType(command.markupType);
        validatePdfTextMarkupQuadPoints(command.quadPoints);
        if (command.text !== undefined) {
            if (typeof command.text !== 'string') throw new TypeError('PDF text-markup text must be a string');
            validatePdfTextString(command.text);
        }
        if (command.color !== undefined) validateRgb(command.color);
        if (command.opacity !== undefined) validatePdfTextMarkupOpacity(command.opacity);
        return;
    }
    if (command.kind === 'pdf.addFreeTextAnnotation') {
        validatePdfFreeTextCommand(command);
        return;
    }
    if (command.kind === 'pdf.addInkAnnotation') {
        validatePdfInkCommand(command);
        if (command.text !== undefined) validatePdfTextString(command.text);
        return;
    }
    if (command.kind === 'pdf.addShapeAnnotation') {
        validatePdfShapeAnnotationCommand(command);
        if (command.text !== undefined) validatePdfTextString(command.text);
        return;
    }
    throw new TypeError(`Unsupported PDF edit command: ${command.kind}`);
}
function buildPdfMutation(model: PdfDocumentModel, commands: readonly Pdf2DocumentEditCommand[], environmentBonds: PdfEnvironment | undefined): PlannedMutation {
    return stagePdfAuthoredContentDrafts(model, planPdfMutation(model, commands, environmentBonds));
}

type Edit<K extends string> = Extract<Pdf2DocumentEditCommand, {kind: K}>;

function planPdfMutation(model: PdfDocumentModel, commands: readonly Pdf2DocumentEditCommand[], environmentBonds: PdfEnvironment | undefined): PlannedMutation {
    const [operation] = commands;
    if (!operation) throw new RangeError('PDF mutation requires a command');
    if (isTextStyleCommand(operation)) return planPdfTextStyle(model, operation, environmentBonds);
    if (operation.kind === 'pdf.setTextBlockGeometry') return planPdfTextBlockGeometry(model, operation, environmentBonds);
    if (operation.kind==='pdf.replaceImageOccurrence' && operation.target?.nested) return planPdfNestedImageReplacement(model,operation);
    if (operation.kind==='pdf.replaceText' && operation.target?.formText)
        return planPdfFormTextReplacement(model,operation,environmentBonds);
    switch (operation.kind) {
        case 'pdf.transformPageContent': return planPdfContentTransform(model, operation);
        case 'pdf.importAnnotations': return buildPdfAnnotationImport(model, operation);
        case 'pdf.importPages': return planPdfPageImport(model, operation);
        case 'pdf.setRequirementPenalty': return planPdfRequirementPenalty(model, operation);
        case 'pdf.setAttachmentCollectionValues': return planPdfAttachmentCollectionValues(model, operation);
        case 'pdf.setAttachmentThumbnail': return planPdfAttachmentThumbnail(model, operation);
        case 'pdf.setCollectionFolderValues': return planPdfCollectionFolderValues(model, operation);
        case 'pdf.setCollectionFolderThumbnail': return planPdfCollectionFolderThumbnail(model, operation);
        case 'pdf.setModelMeasurementCaption': return planPdfModelMeasurementCaption(model, operation);
        case 'pdf.setModelAnimationSpeed': return planPdfModelAnimationSpeed(model, operation);
        case 'pdf.setRichMediaInitialView': return planPdfRichMediaInitialView(model, operation);
        case 'pdf.setClassic3dPlacement': return planPdfClassic3dPlacement(model, operation);
        case 'pdf.setClassic3dNodeVisibility': return planPdfClassic3dNodeVisibility(model, operation);
        case 'pdf.writeOcrTextLayer': return buildPdfOcrLayers(model, operation);
        case 'pdf.writeOcrEditableBlocks': return buildPdfOcrLayers(model, operation);
        case 'pdf.editOcrBlock': return buildPdfOcrLayers(model, operation);
        case 'pdf.setStructureElement': return planPdfStructureMutation(model, operation);
        case 'pdf.setStructureOrder': return planPdfStructureMutation(model, operation);
        case 'pdf.setStructureTableHeaders': return planPdfStructureMutation(model, operation);
        case 'pdf.tagContent': return planPdfContentTag(model, operation);
        case 'pdf.writeContentsPage': return buildPdfContentsPage(model, operation);
    }
    const graphic = planGraphicObject(model, operation);
    if (graphic) return graphic;
    const metadata:Record<string,string|null> = {};
    const catalogMetadata: import('./pdfMetadataEditing.js').CatalogMetadata = {};
    let documentPartRanges: DocumentPartRange[] | undefined;
    const viewerPreferences: import('./pdfViewerPreferencesEditing.js').ViewerPreferences = {};
    const optionalContentMutation = createPdfOptionalContentMutation();
    const annotations = new Map<string, Edit<`pdf.add${string}Annotation` | 'pdf.addEmbeddedMedia'>[]>();
    const pageGeometry = new Map<string, Edit<'pdf.setPageGeometry'>>();
    const pageSurfaces = new Map<string,import('./pdfPageSurfaceEditing.js').Surfaces>();
    const pagePresentation = new Map<string, ReturnType<typeof pdfPagePresentationValues>>();
    let openView: { pageRef?: PdfRefValue; zoom: number } | undefined;
    const pageText = new Map<string, import('./pdfPageDecorations.js').AppendedText[]>();
    const decorationDeletes = new Map<string, Edit<'pdf.removePageDecoration' | 'pdf.removePageWatermark'>[]>();
    const pageVectors = new Map<string, Edit<'pdf.addVectorShape'>[]>();
    const pageTextReplacements = new Map<string, Edit<'pdf.replaceText'>[]>();
    const contentStreams: { ref: import('@mokrew/document/pdf/syntax/pdfValues').PdfRefValue; ast: import('../document/pdfDocumentContentAst.js').ContentAst }[] = [];
    const pageImageReplacements = new Set<string>();
    const pageImageAdditions = new Map<string,import('./pdfImageReplacement.js').ImageAddition[]>();
    const pageImageOccurrenceEdits = new Map<string,import('./pdfImagePlacementEditing.js').ImageCommand[]>();
    const pageTabOrders = new Map<string,TabOrder>();
    const formValues = new Map<string, FormChange>();
    const formIndexes = new Map<string, number[]>();
    const annotationUpdates = new Map<string, Annotation & {command: Edit<`pdf.update${string}Annotation`>}>();
    const annotationStates = new Map<string, Annotation & {command: Edit<'pdf.setAnnotationState'>}>();
    const annotationReviewMetadata = new Map<string, Annotation & {command: Edit<'pdf.updateAnnotationReviewMetadata'>}>();
    const annotationFlags = new Map<string, Annotation & {command: Edit<'pdf.setAnnotationFlags'>}>();
    const annotationDeletes = new Map<string, Set<string>>();
    const popupParentUpdates = new Map<string, {parentRef: PdfRefValue; popupRef: PdfRefValue}>();
    const popupParentDeletes = new Map<string, {parentRef: PdfRefValue; popupRef: PdfRefValue}>();
    const objects = new Map<string, PdfDocumentMutation['objects'][number]>();
    const trailerEntries: Record<string, PdfValue> = {};
    let nextObjectNumber = maxObjectNumber(model) + 1;
    const addObject = (objectRef: PdfRefValue, value: PdfValue) => objects.set(objectKey(objectRef.objectNumber, objectRef.generationNumber), { ref: objectRef, value });
    const addContentStream = (reference: PdfRefValue, ast: import('../document/pdfDocumentContentAst.js').ContentAst) => contentStreams.push({ ref: reference, ast });
    const pendingValue = (objectRef: PdfRefValue) => objects.get(objectKey(objectRef.objectNumber, objectRef.generationNumber))?.value ?? model.objects.get(objectKey(objectRef.objectNumber, objectRef.generationNumber))?.value;
    const pendingDict = (objectRef: PdfRefValue) => {
        const value = pendingValue(objectRef);
        return isPdfDict(value) ? value : null;
    };
    const pendingResolvedDict = (value: PdfValue | undefined) => isPdfDict(value)
        ? value
        : isPdfRef(value) ? pendingDict(value) : null;
    const replaceEntries = (objectRef: PdfRefValue | null, entries: Record<string, PdfValue>) => {
        if (!objectRef) throw new Error('Cannot update a direct PDF dictionary');
        addObject(objectRef, dict(entries));
    };
    const originalPages = model.getPages();
    const virtualPages:import('./pdfPageSequence.js').EditablePage[] = originalPages.map(page=>({ ...page }));
    const detachedPages: EditablePage[] = [];
    const hasPageStructureCommands = commands.some(({ kind }) => ['pdf.insertBlankPage', 'pdf.duplicatePage', 'pdf.deletePage', 'pdf.movePage', 'pdf.keepPages'].includes(kind));
    const pageTree = hasPageStructureCommands ? editablePageTreeContext(model, originalPages) : null;
    function requiredPageTree() {
        if (!pageTree) throw new Error('PDF page edit requires an editable Page Tree');
        return pageTree;
    }
    const catalogRef = isPdfRef(model.trailer.entries.Root) ? model.trailer.entries.Root : null;
    let outlineRootRef = isPdfRef(model.catalog.entries.Outlines) ? model.catalog.entries.Outlines : null;
    let pageTreeChanged = false;
    for (const command of commands) {
        if (command.kind === 'pdf.setMetadata') {
            Object.assign(metadata, command.values);
            const xmp = pdfInfoXmpChanges(command);
            if (xmp) catalogMetadata.xmp = { ...catalogMetadata.xmp, ...xmp };
        }
        else if (command.kind === 'pdf.setDocumentPartRanges') {
            documentPartRanges = command.ranges;
        }
        else if (command.kind === 'pdf.setCatalogMetadata') {
            if (command.language !== undefined) catalogMetadata.language = command.language;
            if (command.xmp) catalogMetadata.xmp = { ...catalogMetadata.xmp, ...command.xmp };
        }
        else if (command.kind === 'pdf.setViewerPreferences') {
            Object.assign(viewerPreferences, pdfViewerPreferencesValues(command));
        }
        else if (command.kind === 'pdf.setPagePresentation') {
            const key = pageObjectKey(pdfPageAt(virtualPages,command.pageNumber));
            pagePresentation.set(key, { ...pagePresentation.get(key), ...pdfPagePresentationValues(command) });
        }
        else if (command.kind === 'pdf.setPageTabOrder') {
            const key = pageObjectKey(pdfPageAt(virtualPages,command.pageNumber));
            const previous = pageTabOrders.get(key);
            pageTabOrders.set(key, {
                pageNumber: command.pageNumber,
                mode: command.mode,
                ...optionalField('widgetIds', command.widgetIds ?? previous?.widgetIds),
            });
        }
        else if (command.kind === 'pdf.setOpenView') {
            openView = { pageRef: pdfPageAt(virtualPages,command.pageNumber)?.pageRef, zoom: pdfOpenViewZoom(command) };
        }
        else if (isPdfOptionalContentCommand(command)) optionalContentMutation.apply(command);
        else if (command.kind === 'pdf.insertBlankPage') {
            const pageRef = ref(nextObjectNumber++);
            const direct={objectType:'Page' as const, objectRef:pageRef, inherited:false};
            const fromCrop={objectType:'default' as const,objectRef:null,inherited:false,defaultFrom:'CropBox' as const};
            const box=[0,0,command.width,command.height];
            virtualPages.splice(command.position - 1, 0, {
                pageRef,
                pageNumber:command.position,
                contents:[],
                bleedBox:[...box], trimBox:[...box], artBox:[...box], userUnit:1,
                inheritance:{
                    ancestors:[requiredPageTree().rootRef],
                    attributes:{
                        Resources:direct, MediaBox:direct, CropBox:direct,
                        Rotate:{objectType:'default',objectRef:null,inherited:false},
                        BleedBox:fromCrop, TrimBox:fromCrop, ArtBox:fromCrop,
                    },
                },
                dict: dict({
                    Type: name('Page'),
                    Parent: requiredPageTree().rootRef,
                    MediaBox: [0, 0, command.width, command.height],
                    CropBox: [0, 0, command.width, command.height],
                    Resources: dict({}),
                }),
                resources: dict({}),
                mediaBox: [0, 0, command.width, command.height],
                cropBox: [0, 0, command.width, command.height],
                rotation: 0,
                blank: true,
            });
            pageTreeChanged = true;
        }
        else if (command.kind === 'pdf.duplicatePage') {
            const sourcePage = pdfPageAt(virtualPages,command.pageNumber);
            const pageRef = ref(nextObjectNumber++);
            const clonedPage = clonePdfPageForDuplication({
                model,
                sourcePage,
                pageRef,
                pageTreeRef: requiredPageTree().rootRef,
                sourceEntries: materializePdfPageTreeLeafEntries(model, sourcePage, requiredPageTree().rootRef),
                objects,
                addObject,
                addContentStream,
                nextRef: () => ref(nextObjectNumber++),
            });
            virtualPages.splice(command.position - 1, 0, clonedPage);
            pageTreeChanged = true;
        }
        else if (command.kind === 'pdf.deletePage') {
            const removed=pdfPageAt(virtualPages,command.pageNumber);
            virtualPages.splice(command.pageNumber - 1, 1);
            assertPageCanBeDetached(model, requiredPageTree(), removed);
            detachedPages.push(removed);
            pageTreeChanged = true;
        }
        else if (command.kind === 'pdf.movePage') {
            const moved=pdfPageAt(virtualPages,command.pageNumber);
            virtualPages.splice(command.pageNumber - 1, 1);
            virtualPages.splice(command.position - 1, 0, moved);
            pageTreeChanged = true;
        }
        else if (command.kind === 'pdf.keepPages') {
            const selected = new Set(command.pageNumbers);
            virtualPages.forEach((page, index) => {
                if (!selected.has(index + 1)) {
                    assertPageCanBeDetached(model, requiredPageTree(), page);
                    detachedPages.push(page);
                }
            });
            const current = [...virtualPages];
            virtualPages.splice(0, virtualPages.length, ...command.pageNumbers.map((pageNumber: number) => pdfPageAt(current,pageNumber)));
            pageTreeChanged = true;
        }
        else if (command.kind === 'pdf.addTextAnnotation' || command.kind === 'pdf.addReplyAnnotation' || command.kind === 'pdf.addLinkAnnotation' ||
            command.kind === 'pdf.addStampAnnotation' || command.kind === 'pdf.addCaretAnnotation' || command.kind === 'pdf.addRedactAnnotation' ||
            command.kind === 'pdf.addPopupAnnotation' || command.kind === 'pdf.addFileAttachmentAnnotation' || command.kind === 'pdf.addTextMarkupAnnotation' ||
            command.kind === 'pdf.addFreeTextAnnotation' || command.kind === 'pdf.addInkAnnotation' || command.kind === 'pdf.addShapeAnnotation' ||
            command.kind === 'pdf.addEmbeddedMedia') {
            const page = pdfPageAt(virtualPages,command.pageNumber);
            const key = pageObjectKey(page);
            const list = annotations.get(key) ?? [];
            list.push(command);
            annotations.set(key, list);
        }
        else if (command.kind === 'pdf.setAnnotationState') {
            const page = pdfPageAt(virtualPages,command.pageNumber);
            const annotation = existingAnnotationContext(model, page, command.annotationId);
            annotationStates.set(annotation.key, { ...annotation, command });
        }
        else if (command.kind === 'pdf.moveAnnotation') {
            const annotation = planPdfAnnotationMove(model, pdfPageAt(virtualPages,command.pageNumber), command);
            addObject(annotation.ref, dict(annotation.entries));
        }
        else if (command.kind === 'pdf.updateAnnotationReviewMetadata') {
            const page = pdfPageAt(virtualPages,command.pageNumber);
            const annotation = existingAnnotationContext(model, page, command.annotationId);
            annotationReviewMetadata.set(annotation.key, { ...annotation, command });
        }
        else if (command.kind === 'pdf.setAnnotationFlags') {
            const page = pdfPageAt(virtualPages,command.pageNumber);
            const annotation = existingAnnotationContext(model, page, command.annotationId);
            annotationFlags.set(annotation.key, { ...annotation, command });
        }
        else if (command.kind === 'pdf.updateTextAnnotation' || command.kind === 'pdf.updateLinkAnnotation' || command.kind === 'pdf.updateStampAnnotation' ||
            command.kind === 'pdf.updateCaretAnnotation' || command.kind === 'pdf.updateRedactAnnotation' || command.kind === 'pdf.updatePopupAnnotation' ||
            command.kind === 'pdf.updateFileAttachmentAnnotation' || command.kind === 'pdf.updateTextMarkupAnnotation' || command.kind === 'pdf.updateFreeTextAnnotation' ||
            command.kind === 'pdf.updateInkAnnotation' || command.kind === 'pdf.updateShapeAnnotation') {
            const page = pdfPageAt(virtualPages,command.pageNumber);
            const annotation = existingAnnotationContext(model, page, command.annotationId);
            annotationUpdates.set(annotation.key, { ...annotation, command });
        }
        else if (command.kind === 'pdf.deleteAnnotation') {
            const page = pdfPageAt(virtualPages,command.pageNumber);
            const annotation = existingAnnotationContext(model, page, command.annotationId);
            const key = pageObjectKey(page);
            const deleted = annotationDeletes.get(key) ?? new Set<string>();
            for (const member of deletionGroup(model, page, annotation)) {
                deleted.add(member.key);
                annotationUpdates.delete(member.key);
                annotationStates.delete(member.key);
                annotationReviewMetadata.delete(member.key);
                annotationFlags.delete(member.key);
            }
            annotationDeletes.set(key, deleted);
            const parentRef = annotation.entries.Parent;
            if (isPdfName(annotation.entries.Subtype) && annotation.entries.Subtype.value === 'Popup' && isPdfRef(parentRef)) {
                popupParentDeletes.set(objectKey(parentRef.objectNumber, parentRef.generationNumber), { parentRef, popupRef: annotation.ref });
            }
        }
        else if (command.kind === 'pdf.setPageGeometry') {
            const key = pageObjectKey(pdfPageAt(virtualPages,command.pageNumber));
            pageGeometry.set(key, { ...(pageGeometry.get(key) ?? {}), ...command });
        }
        else if (command.kind === 'pdf.setPageBackground' || command.kind === 'pdf.addImageWatermark') {
            const last = command.lastPage ?? command.pageNumber;
            for (const page of virtualPages.slice(command.pageNumber - 1, last)) {
                const key = pageObjectKey(page);
                const surface:import('./pdfPageSurfaceEditing.js').Surfaces = pageSurfaces.get(key) ?? { watermarks: [] };
                if (command.kind === 'pdf.setPageBackground') surface.background = command;
                else surface.watermarks.push(command);
                pageSurfaces.set(key, surface);
            }
        }
        else if (command.kind === 'pdf.addVectorShape') {
            const key = pageObjectKey(pdfPageAt(virtualPages,command.pageNumber));
            const list = pageVectors.get(key) ?? [];
            list.push(command);
            pageVectors.set(key, list);
        }
        else if (command.kind==='pdf.removePageWatermark'||command.kind==='pdf.removePageDecoration') {
            const key=pageObjectKey(pdfPageAt(virtualPages,command.pageNumber));
            const list=decorationDeletes.get(key)??[];
            if(list.some(item=>item.nodeId===command.nodeId))throw new Error('同一装饰不能重复移除。');
            list.push(command);
            decorationDeletes.set(key,list);
        }
        else if (command.kind === 'pdf.appendText') {
            const key = pageObjectKey(pdfPageAt(virtualPages,command.pageNumber));
            const list = pageText.get(key) ?? [];
            list.push(command);
            pageText.set(key, list);
        }
        else if (command.kind === 'pdf.replaceText') {
            const page = pdfPageAt(virtualPages,command.pageNumber);
            const key = pageObjectKey(page);
            const list = pageTextReplacements.get(key) ?? [];
            list.push(command);
            pageTextReplacements.set(key, list);
        }
        else if (command.kind === 'pdf.replaceImage' || command.kind === 'pdf.addImage') {
            const page = pdfPageAt(virtualPages,command.pageNumber);
            const addition = applyPdfPageImageCommand({
                model,pendingValue,command,
                page,
                nextRef: () => ref(nextObjectNumber++),
                addObject,
                resolveDictionary: pendingResolvedDict,
            });
            const pageKey = pageObjectKey(page);
            if (addition) {
                const additions = pageImageAdditions.get(pageKey) ?? [];
                additions.push(addition);
                pageImageAdditions.set(pageKey, additions);
            }
            else pageImageReplacements.add(pageKey);
        }
        else if (isImageCommand(command)) {
            const key = pageObjectKey(pdfPageAt(virtualPages,command.pageNumber));
            const edits = pageImageOccurrenceEdits.get(key) ?? [];
            edits.push(command);
            pageImageOccurrenceEdits.set(key, edits);
        }
        else if (command.kind === 'pdf.setSignatureAppearance') {
            writePdfSignatureAppearance(model, command, () => ref(nextObjectNumber++), addObject);
        }
        else if (command.kind === 'pdf.updateFormField') {
            writePdfFormDefinition(model, command, addObject, () => ref(nextObjectNumber++));
        }
        else if (command.kind === 'pdf.addFormField') {
            writePdfFormFieldCreation({ model, page: pdfPageAt(virtualPages,command.pageNumber), command, addObject, nextRef: () => ref(nextObjectNumber++) });
        }
        else if (command.kind === 'pdf.duplicateFormField') {
            writePdfFormFieldDuplicate({model,page:pdfPageAt(virtualPages,command.pageNumber),command,addObject,nextRef:()=>ref(nextObjectNumber++)});
        }
        else if (command.kind === 'pdf.importFormData') {
            for (const fill of planPdfFormImport(model, command)) applyPdfFormCommandValues(model, fill, formValues, formIndexes);
        }
        else if (command.kind === 'pdf.setFormAction') {
            for(const {ref,value} of planPdfFormAction(model,command))addObject(ref,value);
        }
        else if (isPdfFlattenCommand(command)) {
            writePdfFlatten(model, command, addObject, addContentStream, () => ref(nextObjectNumber++));
        }
        else if (command.kind === 'pdf.setFormFieldValue' || command.kind === 'pdf.resetForm' || command.kind === 'pdf.executeFormAction') {
            applyPdfFormCommandValues(model, command, formValues, formIndexes);
        }
        else if (isOutlineCommand(command)) {
            writePdfOutlineCommand({
                getRootRef: () => outlineRootRef,
                createRoot: () => {
                    if (!catalogRef) throw new Error('PDF outline creation requires an editable indirect Catalog');
                    outlineRootRef = ref(nextObjectNumber++);
                    replaceEntries(outlineRootRef, { Type: name('Outlines') });
                    const catalog = pendingDict(catalogRef);
                    if (!catalog) throw new Error('PDF Catalog is not an editable indirect dictionary');
                    replaceEntries(catalogRef, { ...catalog.entries, Outlines: outlineRootRef });
                    return outlineRootRef;
                },
                pendingDict,
                replaceEntries,
                nextRef: () => ref(nextObjectNumber++),
                virtualPages,
                name,
                sameRef,
            }, command);
        }
    }
    if (Object.keys(metadata).length > 0) {
        trailerEntries.Info = writePdfMetadata({
            model,
            addObject,
            nextRef: () => ref(nextObjectNumber++),
        }, metadata);
    }
    if (documentPartRanges) writePdfDocumentPartRanges({ model, pendingDict, replaceEntries, virtualPages, sameRef }, documentPartRanges);
    if (Object.keys(catalogMetadata).length > 0) {
        writePdfCatalogMetadata({ model, pendingDict, replaceEntries, addObject, nextRef: () => ref(nextObjectNumber++) }, catalogMetadata);
    }
    if (Object.keys(viewerPreferences).length > 0) {
        writePdfViewerPreferences({ model, pendingDict, replaceEntries }, viewerPreferences);
    }
    if (openView) {
        const catalog = catalogRef ? pendingDict(catalogRef) : undefined;
        if (!catalog || !openView.pageRef || !virtualPages.some((page) => sameRef(page.pageRef, openView.pageRef))) {
            throw new Error('PDF opening view requires an editable Catalog and a live page reference');
        }
        const OpenAction = pdfOpenViewDestination(model, catalog.entries, openView.pageRef, openView.zoom);
        replaceEntries(catalogRef, { ...catalog.entries, OpenAction });
    }
    optionalContentMutation.write({ model, pendingDict, replaceEntries });
    if ([...pageTabOrders.values()].some(command => (command.mode === 'A' || command.mode === 'W') && !validPdfPageTabs(model,command.mode))) {
        const catalog = catalogRef ? pendingDict(catalogRef) : null;
        if (!catalog) throw new Error('PDF 2.0 tab order requires an editable Catalog');
        const current = model.resolve(catalog.entries.Version);
        if (!(isPdfName(current) && Number(current.value) >= 2)) replaceEntries(catalogRef, { ...catalog.entries, Version: name('2.0') });
    }
    if(pageTreeChanged)reflowPdfFolios(model,originalPages,virtualPages,pageText,pageObjectKey);
    const siblingOrder = pageTreeChanged && commands.every(command=>command.kind==='pdf.movePage')
        ? pdfSiblingPageOrder(model,requiredPageTree(),originalPages,virtualPages) : undefined;
    const rebuildPageTree = pageTreeChanged && !siblingOrder;
    let appendedTextFontRef: PdfRefValue | null = null;
    const pageSurfaceImages:import('./pdfPageSurfaceEditing.js').SurfaceImages = new Map<Background | Watermark, {width:number; height:number; ref:PdfRefValue}>();
    const touchedPages = new Set([...annotations.keys(), ...annotationDeletes.keys(), ...pageGeometry.keys(), ...pagePresentation.keys(), ...pageTabOrders.keys(),
        ...pageText.keys(), ...decorationDeletes.keys(), ...pageImageReplacements, ...pageImageAdditions.keys(), ...pageImageOccurrenceEdits.keys(), ...pageSurfaces.keys(), ...pageVectors.keys()]);
    for (const page of virtualPages) {
        const pageKey = pageObjectKey(page);
        if (!rebuildPageTree && !page.blank && !page.created && !touchedPages.has(pageKey)) continue;
        if (!page?.pageRef) {
            throw new Error('PDF page does not have an editable indirect object');
        }
        const entries = rebuildPageTree
            ? materializePdfPageTreeLeafEntries(model, page, requiredPageTree().rootRef)
            : { ...page.dict.entries };
        const geometry = pageGeometry.get(pageKey);
        if (geometry?.rotation !== undefined) entries.Rotate = geometry.rotation;
        if (geometry?.mediaBox !== undefined) entries.MediaBox = [...geometry.mediaBox];
        if (geometry?.cropBox !== undefined) entries.CropBox = [...geometry.cropBox];
        if (geometry?.bleedBox !== undefined) entries.BleedBox = [...geometry.bleedBox];
        if (geometry?.trimBox !== undefined) entries.TrimBox = [...geometry.trimBox];
        if (geometry?.artBox !== undefined) entries.ArtBox = [...geometry.artBox];
        if (geometry?.userUnit !== undefined) entries.UserUnit = geometry.userUnit;
        const presentation = pagePresentation.get(pageKey);
        if (presentation) writePdfPagePresentation(entries, presentation, model);
        if (page.resourceOverride) entries.Resources = page.resourceOverride;
        const additions = annotations.get(pageKey) ?? [];
        const deletedAnnotations = annotationDeletes.get(pageKey) ?? new Set<string>();
        if (additions.length > 0 || deletedAnnotations.size > 0) {
            const existingAnnots = resolveArray(model, page.dict.entries.Annots)
                .filter((value) => !isPdfRef(value)
                    || !deletedAnnotations.has(objectKey(value.objectNumber, value.generationNumber)));
            const annotationRefs: PdfRefValue[] = [];
            for (const addition of additions) {
                const annotationRef = ref(nextObjectNumber++);
                annotationRefs.push(annotationRef);
                if (addition.kind === 'pdf.addTextMarkupAnnotation') {
                    const color = addition.color ?? [1, 0.92, 0.2];
                    const opacity = addition.opacity ?? 0.35;
                    const appearanceRef = ref(nextObjectNumber++);
                    addObject(appearanceRef, createPdfTextMarkupAppearanceStream(addition.markupType, addition.quadPoints, color, opacity));
                    addObject(annotationRef, dict({
                        Type: name('Annot'),
                        Subtype: name(addition.markupType),
                        Rect: pdfTextMarkupRect(addition.quadPoints),
                        QuadPoints: [...addition.quadPoints],
                        ...(addition.text ? { Contents: encodeTextValue(addition.text) } : {}),
                        F: 4,
                        C: [...color],
                        CA: opacity,
                        P: page.pageRef,
                        AP: dict({ N: appearanceRef }),
                        ...pdfAnnotationTimestampEntries(addition),
                    }));
                }
                else if (addition.kind === 'pdf.addLinkAnnotation') {
                    addObject(annotationRef, dict(createPdfLinkAnnotationEntries(addition, page.pageRef, virtualPages)));
                }
                else if (addition.kind === 'pdf.addStampAnnotation') {
                    const style = pdfStampAnnotationStyle(addition);
                    const appearanceRef = ref(nextObjectNumber++);
                    const artwork = style.stampName === 'Custom'
                        ? addPdfImageObjects(pdfImportedImage(addition), () => ref(nextObjectNumber++), addObject)
                        : undefined;
                    addObject(appearanceRef, createPdfStampAnnotationAppearanceStream(style, artwork));
                    addObject(annotationRef, dict({ Type: name('Annot'), Subtype: name('Stamp'), Rect: style.rect, Name: name(style.stampName),
                        ...(style.text ? { Contents: encodeTextValue(style.text) } : {}), ...(addition.authorName ? { T: encodeTextValue(addition.authorName.trim()) } : {}),
                        F: 4, C: style.color, CA: style.opacity, P: page.pageRef, AP: dict({ N: appearanceRef }), ...pdfAnnotationTimestampEntries(addition) }));
                }
                else if (addition.kind === 'pdf.addCaretAnnotation') {
                    const style = pdfCaretAnnotationStyle(addition); const appearanceRef = ref(nextObjectNumber++);
                    addObject(appearanceRef, createPdfCaretAnnotationAppearanceStream(style));
                    const quads = addition.replacementQuads;
                    const shared = {Type:name('Annot'), F:4, C:style.color, CA:style.opacity, P:page.pageRef,
                        ...pdfAnnotationTimestampEntries(addition)};
                    addObject(annotationRef, dict({ ...shared, Subtype:name('Caret'), Rect:style.rect, Sy:name(style.symbol),
                        ...(style.text ? { Contents:encodeTextValue(style.text) } : {}),
                        ...(quads ? { IT:name('Replace'), Subj:encodeTextValue('替换符批注') } : {}), AP:dict({ N:appearanceRef }) }));
                    if (quads) {
                        const strikeRef = ref(nextObjectNumber++), strikeAppearance = ref(nextObjectNumber++);
                        annotationRefs.push(strikeRef);
                        addObject(strikeAppearance, createPdfTextMarkupAppearanceStream('StrikeOut', quads, style.color, style.opacity));
                        addObject(strikeRef, dict({ ...shared, Subtype:name('StrikeOut'), IT:name('StrikeOutTextEdit'),
                            RT:name('Group'), IRT:annotationRef, QuadPoints:[...quads], Rect:pdfTextMarkupRect(quads), AP:dict({N:strikeAppearance}) }));
                    }
                }
                else if (addition.kind === 'pdf.addRedactAnnotation') {
                    addPdfRedactAnnotation({ command: addition, annotationRef, pageRef: page.pageRef, nextRef: () => ref(nextObjectNumber++), addObject });
                }
                else if (addition.kind === 'pdf.addPopupAnnotation') {
                    const parentRef = requiredPdfAnnotationRef(addition.parentAnnotationId);
                    addObject(annotationRef, dict({ Type: name('Annot'), Subtype: name('Popup'), Rect: pdfPopupRect(addition), Parent: parentRef, Open: addition.open ?? false, F: 4, P: page.pageRef }));
                    popupParentUpdates.set(objectKey(parentRef.objectNumber, parentRef.generationNumber), { parentRef, popupRef: annotationRef });
                }
                else if (addition.kind === 'pdf.addFileAttachmentAnnotation') {
                    addPdfFileAttachmentAnnotation({ command: addition, annotationRef, pageRef: page.pageRef, nextRef: () => ref(nextObjectNumber++), addObject });
                }
                else if (addition.kind === 'pdf.addEmbeddedMedia') {
                    addPdfEmbeddedMediaAnnotation({ command:addition,annotationRef,pageRef:page.pageRef,nextRef:() => ref(nextObjectNumber++),addObject });
                }
                else if (addition.kind === 'pdf.addReplyAnnotation') {
                    const reply = createPdfReplyAnnotationEntries(addition, requiredPdfAnnotationRef(addition.parentAnnotationId), page.pageRef);
                    if (!addition.stateModel) {
                        const appearanceRef = ref(nextObjectNumber++);
                        addObject(appearanceRef, createPdfNoteAppearance(reply.Rect, reply.C, 1, true));
                        addObject(annotationRef, dict({...reply, AP: dict({ N: appearanceRef })}));
                    } else addObject(annotationRef, dict(reply));
                }
                else if (addition.kind === 'pdf.addFreeTextAnnotation') {
                    const style = pdfFreeTextStyle(addition);
                    const appearanceRef = ref(nextObjectNumber++);
                    addObject(appearanceRef, createPdfFreeTextAppearanceStream(style));
                    addObject(annotationRef, dict({Type:name('Annot'),Subtype:name('FreeText'),F:4,P:page.pageRef,AP:dict({N:appearanceRef}),
                        ...pdfFreeTextEntries(style),...pdfAnnotationTimestampEntries(addition)}));
                }
                else if (addition.kind === 'pdf.addInkAnnotation') {
                    const style = pdfInkStyle(addition);
                    if (!style.inkList) throw new Error('Missing PDF ink strokes');
                    const appearanceRef = ref(nextObjectNumber++);
                    addObject(appearanceRef, createPdfInkAppearanceStream(style));
                    addObject(annotationRef, dict({ Type: name('Annot'), Subtype: name('Ink'), Rect: style.rect, InkList: style.inkList,
                        ...(style.pressure ? {MokrewInkPressure:style.pressure} : {}), BS: dict({ Type: name('Border'), W: style.width, S: name('S') }),
                        ...(style.text ? { Contents: style.text } : {}), F: 4, C: [...style.color], CA: style.opacity, P: page.pageRef,
                        AP: dict({ N: appearanceRef }), ...pdfAnnotationTimestampEntries(addition) }));
                }
                else if (addition.kind === 'pdf.addShapeAnnotation') {
                    const style = pdfShapeAnnotationStyle(addition);
                    const appearanceRef = ref(nextObjectNumber++);
                    addObject(appearanceRef, createPdfShapeAnnotationAppearanceStream(style));
                    addObject(annotationRef, dict(writePdfShapeProperties({ Type: name('Annot'), Subtype: name(style.shapeType),
                        F: 4, P: page.pageRef, AP: dict({ N: appearanceRef }), ...pdfAnnotationTimestampEntries(addition) }, style)));
                }
                else {
                    const rectangle = [addition.x, addition.y, addition.x + addition.width, addition.y + addition.height];
                    const color = addition.color ?? [1, 0.82, 0];
                    const opacity = addition.opacity ?? 1;
                    const appearanceRef = ref(nextObjectNumber++);
                    addObject(appearanceRef, createPdfNoteAppearance(rectangle, color, opacity));
                    addObject(annotationRef, dict({
                        Type: name('Annot'),
                        Subtype: name('Text'),
                        Rect: rectangle,
                        Contents: encodeTextValue(addition.text),
                        Name: name('Note'),
                        F: 4,
                        C: color, CA: opacity, AP: dict({ N: appearanceRef }),
                        ...(addition.authorName ? { T: encodeTextValue(addition.authorName) } : {}),
                        ...(addition.open !== undefined ? { Open: addition.open } : {}),
                        P: page.pageRef,
                        ...pdfAnnotationTimestampEntries(addition),
                    }));
                }
            }
            const nextAnnotations = [...existingAnnots, ...annotationRefs];
            if (nextAnnotations.length > 0) entries.Annots = nextAnnotations;
            else delete entries.Annots;
        }
        const tabOrder = pageTabOrders.get(pageKey);
        if (tabOrder) writePdfTabOrder(model, entries, tabOrder);
        for (const target of decorationDeletes.get(pageKey)??[]) removePdfDecoration(model,page,entries,target);
        const textAdditions = pageText.get(pageKey) ?? [];
        if(textAdditions.length||pageImageAdditions.has(pageKey)){
            if(textAdditions.length)replacePdfDecorations(model,page,entries,textAdditions);
            if (entries.Contents!==undefined) entries.Contents=isolatePdfPageOverlayState(model,entries.Contents,operators=>{
                const id=ref(nextObjectNumber++);
                addObject(id,stream(Buffer.alloc(0)));
                addContentStream(id,createPdfAuthoredContentStreamAst(model,id,operators.map(operator=>({operator,operands:[]}))));
                return id;
            });
        }
        if (textAdditions.length > 0) {
            const needsHelvetica=textAdditions.some(c=>!c.watermarkGlyphs);
            if (needsHelvetica && !appendedTextFontRef) {
                const catalogVersion = catalogRef ? pendingDict(catalogRef)?.entries.Version : undefined;
                const pendingVersion = isPdfRef(catalogVersion) ? pendingValue(catalogVersion) : catalogVersion;
                const completeMetrics = Number(effectivePdfVersion(model)) >= 2
                    || isPdfName(pendingVersion) && Number(pendingVersion.value) >= 2;
                appendedTextFontRef = writePdfAppendedTextFont({
                    nextRef: () => ref(nextObjectNumber++),addObject,completeMetrics,
                });
            }
            const resourceEntries = pendingResolvedDict(entries.Resources)?.entries ?? page.resources.entries;
            const fontDictionary = pendingResolvedDict(resourceEntries.Font);
            const existingFonts = { ...fontDictionary?.entries };
            let fontName = 'MokrewHelvetica';
            for (let suffix = 2; Object.hasOwn(existingFonts, fontName); suffix += 1) fontName = 'MokrewHelvetica' + suffix;
            if (needsHelvetica) existingFonts[fontName]=appendedTextFontRef;
            const states = { ...pendingResolvedDict(resourceEntries.ExtGState)?.entries };
            const usedOpacity = new Map<number, string>();
            function textOpacityName(opacity?: number) {
                if (opacity===undefined || opacity===1) return undefined;
                const cached=usedOpacity.get(opacity);
                if (cached) return cached;
                let stateName='MokrewTextAlpha';
                for (let index=2; Object.hasOwn(states,stateName); index++) stateName='MokrewTextAlpha'+index;
                states[stateName]=dict({Type:name('ExtGState'),CA:opacity,ca:opacity});
                usedOpacity.set(opacity,stateName);
                return stateName;
            }
            const groups=textAdditions.some(c=>c.decoration)?textAdditions.map(c=>[c]):[textAdditions];
            for(const group of groups){
                const contentRef = ref(nextObjectNumber++);
                const first=group[0];
                if (!first) continue;
                addObject(contentRef, stream(Buffer.alloc(0),first.decoration?pdfDecorationMetadata(first.decoration):{}));
                const operations=group.flatMap(command=>{
                    const alpha=textOpacityName(command.opacity);
                    if(!command.watermarkGlyphs)return pdfAppendedTextOperations(command,fontName,alpha);
                    let prefix='MokrewWatermark';
                    for(let i=2;Object.hasOwn(existingFonts,prefix+'1');i++)prefix='MokrewWatermark'+i;
                    const {codes,fonts}=buildPdfOutlineFonts({runs:[command],glyphs:command.watermarkGlyphs},value=>{
                        const id=ref(nextObjectNumber++);
                        addObject(id,value);
                        return id;
                    },prefix);
                    Object.assign(existingFonts,fonts);
                    const encoded=Array.from(command.text,char=>{
                        const code=codes.get(char);
                        if (!code) throw new Error('Missing PDF watermark glyph');
                        return String.fromCharCode(parseInt(code.hex,16));
                    }).join('');
                    return pdfAppendedTextOperations(command,prefix+'1',alpha,encoded);
                });
                addContentStream(contentRef,createPdfAuthoredContentStreamAst(model, contentRef,
                    first.decoration?pdfDecorationOperations(first.decoration,operations):operations));
                entries.Contents = appendPdfPageContent(model, entries.Contents, contentRef);
            }
            entries.Resources = dict({
                ...resourceEntries,
                Font: dict(existingFonts),
                ...(usedOpacity.size ? {ExtGState:dict(states)} : {}),
            });
        }
        appendPdfPageImageContent({
            model,
            entries,
            additions: pageImageAdditions.get(pageKey) ?? [],
            nextRef: () => ref(nextObjectNumber++),
            addObject,
            addContentStream,
        });
        writePdfImageOccurrenceCommands({ model, page, entries, commands: pageImageOccurrenceEdits.get(pageKey) ?? [], nextRef: () => ref(nextObjectNumber++), addObject, addContentStream,
            resolveValue: value => isPdfRef(value) ? pendingValue(value) : value, resolveDictionary: pendingResolvedDict });
        const surfaces = pageSurfaces.get(pageKey);
        if (surfaces) writePdfPageSurfaces({ page, entries, ...surfaces, imageCache: pageSurfaceImages, nextRef: () => ref(nextObjectNumber++), addObject,
            resolveValue: value => isPdfRef(value) ? pendingValue(value) : value, resolveDictionary: pendingResolvedDict });
        const vectors = pageVectors.get(pageKey);
        if (vectors) writePdfPageVectors({ model, entries, commands: vectors, nextRef: () => ref(nextObjectNumber++), addObject, addContentStream,
            resolveValue: (value: unknown) => isPdfRef(value) ? pendingValue(value) : value });
        addObject(page.pageRef, dict(entries));
    }
    for (const page of virtualPages) {
        const replacements = page.blank ? undefined : pageTextReplacements.get(pageObjectKey(page));
        if (!replacements?.length) continue;
        contentStreams.push(...createPdfPageTextStreamEdits(model, page, replacements, environmentBonds));
    }
    for (const update of annotationUpdates.values()) {
        const command = update.command;
        const entries = { ...update.entries };
        if ('modifiedAt' in command && command.modifiedAt) entries.M = command.modifiedAt;
        if (command.kind === 'pdf.updatePopupAnnotation') {
            addObject(update.ref, dict(updatePdfPopupAnnotationEntries(entries, command)));
            continue;
        }
        if (command.kind === 'pdf.updateLinkAnnotation') {
            addObject(update.ref, dict(updatePdfLinkAnnotationEntries(entries, command, virtualPages)));
            continue;
        }
        if (command.kind === 'pdf.updateStampAnnotation') {
            const style = pdfStampAnnotationStyle(command, entries);
            Object.assign(entries, { Rect: style.rect, Name: name(style.stampName), C: style.color, CA: style.opacity });
            if (command.text !== undefined) {
                if (style.text) entries.Contents = encodeTextValue(style.text); else delete entries.Contents;
            }
            if (style.stampName === 'Custom') {
                // The existing appearance is mapped from its BBox to the new annotation Rect.
                addObject(update.ref, dict(entries));
                continue;
            }
            const appearanceRef = ref(nextObjectNumber++);
            addObject(appearanceRef, createPdfStampAnnotationAppearanceStream(style));
            setPdfNormalAppearance(model, entries, appearanceRef); addObject(update.ref, dict(entries)); continue;
        }
        if (command.kind === 'pdf.updateCaretAnnotation') {
            const style = pdfCaretAnnotationStyle(command, entries);
            Object.assign(entries, { Rect: style.rect, Sy: name(style.symbol), C: style.color, CA: style.opacity });
            if (style.text) entries.Contents = style.text; else delete entries.Contents;
            const appearanceRef = ref(nextObjectNumber++); addObject(appearanceRef, createPdfCaretAnnotationAppearanceStream(style));
            setPdfNormalAppearance(model, entries, appearanceRef); addObject(update.ref, dict(entries)); continue;
        }
        if (command.kind === 'pdf.updateRedactAnnotation') {
            updatePdfRedactAnnotation({ model, command, entries, annotationRef: update.ref, nextRef: () => ref(nextObjectNumber++), addObject }); continue;
        }
        if (command.kind === 'pdf.updateFileAttachmentAnnotation') {
            updatePdfFileAttachmentAnnotation({ model, objects, command, entries, annotationRef: update.ref, nextRef: () => ref(nextObjectNumber++), addObject });
            continue;
        }
        if (command.kind === 'pdf.updateTextMarkupAnnotation') {
            const quadPoints = command.quadPoints ?? entries.QuadPoints;
            if (!finiteArray(quadPoints)) throw new Error('PDF text-markup annotation has no editable QuadPoints');
            const markupType = isPdfName(entries.Subtype) ? entries.Subtype.value : undefined;
            validatePdfTextMarkupType(markupType);
            const color = command.color ?? (finiteArray(entries.C) ? entries.C : [1, 0.92, 0.2]);
            const opacity = command.opacity ?? (typeof entries.CA === 'number' ? entries.CA : 0.35);
            if (command.quadPoints !== undefined) {
                entries.QuadPoints = [...command.quadPoints];
                entries.Rect = pdfTextMarkupRect(command.quadPoints);
            }
            if (command.text !== undefined) {
                if (command.text.length > 0) entries.Contents = encodeTextValue(command.text);
                else delete entries.Contents;
            }
            if (command.color !== undefined) entries.C = [...command.color];
            if (command.opacity !== undefined) entries.CA = command.opacity;
            const appearanceRef = ref(nextObjectNumber++);
            addObject(appearanceRef, createPdfTextMarkupAppearanceStream(markupType, quadPoints, color, opacity));
            setPdfNormalAppearance(model, entries, appearanceRef);
            addObject(update.ref, dict(entries));
            continue;
        }
        if (command.kind === 'pdf.updateFreeTextAnnotation') {
            const style=pdfFreeTextStyle(command,{...entries,BS:model.resolve(entries.BS)});
            Object.assign(entries,pdfFreeTextEntries(style));
            const appearanceRef = ref(nextObjectNumber++);
            addObject(appearanceRef, createPdfFreeTextAppearanceStream(style));
            setPdfNormalAppearance(model, entries, appearanceRef);
            addObject(update.ref, dict(entries));
            continue;
        }
        if (command.kind === 'pdf.updateInkAnnotation') {
            const allowPath = supportsPdfAnnotationPath(model,'Ink');
            const style = pdfInkStyle(command, entries, value=>model.resolve(value),allowPath);
            Object.assign(entries, { Rect: style.rect, BS: dict({ Type: name('Border'), W: style.width, S: name('S') }), C: [...style.color], CA: style.opacity });
            if (style.inkList) entries.InkList = style.inkList;
            if (style.pressure) entries.MokrewInkPressure=style.pressure;
            else delete entries.MokrewInkPressure;
            if (allowPath && command.inkList !== undefined) delete entries.Path;
            if (style.text) entries.Contents = style.text; else delete entries.Contents;
            const appearanceRef = ref(nextObjectNumber++);
            addObject(appearanceRef, createPdfInkAppearanceStream(style));
            setPdfNormalAppearance(model, entries, appearanceRef);
            addObject(update.ref, dict(entries));
            continue;
        }
        if (command.kind === 'pdf.updateShapeAnnotation') {
            const originals = Object.fromEntries(Object.entries(entries).map(([key, value]) => [key, model.resolve(value)]));
            const allowPath = supportsPdfAnnotationPath(model,isPdfName(originals.Subtype) ? originals.Subtype.value : '');
            const style = pdfShapeAnnotationStyle(command,{...originals,Measure:entries.Measure},value=>model.resolve(value),allowPath);
            writePdfShapeProperties(entries, style, originals.BS);
            if (allowPath && command.geometry !== undefined) delete entries.Path;
            const appearanceRef = ref(nextObjectNumber++);
            addObject(appearanceRef, createPdfShapeAnnotationAppearanceStream(style));
            setPdfNormalAppearance(model, entries, appearanceRef); addObject(update.ref, dict(entries)); continue;
        }
        if (command.text !== undefined) entries.Contents = encodeTextValue(command.text);
        if (command.x !== undefined) {
            entries.Rect = [command.x, command.y, command.x + command.width, command.y + command.height];
        }
        if (command.color !== undefined) entries.C = [...command.color];
        if (command.opacity !== undefined) entries.CA = command.opacity;
        if (command.authorName !== undefined) entries.T = encodeTextValue(command.authorName);
        if (command.open !== undefined) entries.Open = command.open;
        if (command.x !== undefined || command.color !== undefined || command.opacity !== undefined || !entries.AP) {
            const rectangle = model.resolve(entries.Rect);
            if (finiteArray(rectangle) && rectangle.length === 4) {
                const appearanceRef = ref(nextObjectNumber++);
                const color = model.resolve(entries.C);
                addObject(appearanceRef, createPdfNoteAppearance(rectangle, rgb(color,[1, .82, 0]),
                    typeof entries.CA === 'number' ? entries.CA : 1, Boolean(entries.IRT)));
                setPdfNormalAppearance(model, entries, appearanceRef);
            }
        }
        addObject(update.ref, dict(entries));
    }
    for (const update of annotationStates.values()) {
        const annotation = pendingDict(update.ref);
        if (!annotation) throw new Error(`PDF annotation review state cannot be written: ${update.key}`);
        replaceEntries(update.ref, {
            ...annotation.entries,
            StateModel: update.command.stateModel,
            State: update.command.state,
            ...(update.command.modifiedAt ? { M: update.command.modifiedAt } : {}),
        });
    }
    for (const update of annotationFlags.values()) {
        const annotation = pendingDict(update.ref);
        if (!annotation) throw new Error(`PDF annotation flags cannot be written: ${update.key}`);
        replaceEntries(update.ref, { ...annotation.entries, F: update.command.flags });
    }
    for (const update of annotationReviewMetadata.values()) {
        const annotation = pendingDict(update.ref);
        if (!annotation) throw new Error(`PDF annotation review metadata cannot be written: ${update.key}`);
        replaceEntries(update.ref, updatePdfAnnotationReviewMetadataEntries(annotation.entries, update.command));
    }
    for (const [parentKey, { parentRef, popupRef }] of popupParentUpdates) {
        const parent = pendingDict(parentRef);
        if (!parent) throw new Error(`PDF Popup parent cannot be written: ${parentKey}`);
        replaceEntries(parentRef, { ...parent.entries, Popup: popupRef });
    }
    for (const [parentKey, { parentRef, popupRef }] of popupParentDeletes) {
        const parent = pendingDict(parentRef);
        if (!parent) throw new Error(`PDF Popup parent cannot be written: ${parentKey}`);
        const entries = { ...parent.entries };
        if (sameRef(entries.Popup, popupRef)) delete entries.Popup;
        replaceEntries(parentRef, entries);
    }
    if (siblingOrder) {
        for (const {ref,value} of siblingOrder) addObject(ref,value);
    } else if (pageTreeChanged) {
        removePageStructures(model,detachedPages,addObject);
        for (const page of detachedPages) {
            if (!page?.pageRef) continue;
            const original = model.objects.get(pageObjectKey(page));
            if (!isPdfDict(original?.value)) continue;
            const entries = { ...original.value.entries };
            delete entries.Parent;
            addObject(page.pageRef, dict(entries));
        }
        const leafRefs=virtualPages.map(({pageRef})=>pageRef);
        const tree=requiredPageTree();
        for (const node of tree.nodes.values()) {
            const root=sameRef(node.ref,tree.rootRef);
            if (node.kidsRef) addObject(node.kidsRef,root ? leafRefs : []);
            if (root) continue;
            const entries:PdfDictValue["entries"] = { ...node.value.entries, Kids: node.kidsRef ?? [], Count: 0 };
            delete entries.Parent;
            addObject(node.ref, dict(entries));
        }
        addObject(tree.rootRef, dict({
            ...tree.root.entries,
            Kids: isPdfRef(tree.root.entries.Kids) ? tree.root.entries.Kids : leafRefs,
            Count: virtualPages.length,
        }));
    }
    writePdfPageLabelRanges({ model, commands, catalogRef, pendingDict, replaceEntries, dict, name });
    writePdfNamedDestinations({ model, commands, pages: virtualPages, catalogRef, objects, addObject, replaceEntries, nextRef: () => ref(nextObjectNumber++), dict });
    writePdfAttachments({ model, commands, catalogRef, objects, addObject, replaceEntries, nextRef: () => ref(nextObjectNumber++), dict, name, stream });
    if (formValues.size > 0) {
        applyPdfStandardCalculations(model,formValues);
        writePdfFormFieldValues({ model, ...optionalField('environmentBonds', environmentBonds), formValues, formIndexes, addObject, nextRef: () => ref(nextObjectNumber++), catalogRef, pendingDict, replaceEntries });
    }
    // Preserve the header. Declare the newest feature written by this revision.
    // FreeText always emits BS, and Redact itself requires PDF 1.7.
    // A reply writes both IRT and RT.
    // Text markup emits CA (constant opacity) even at its default opacity.
    const minimumVersion = commands.some(command => ['pdf.addFreeTextAnnotation','pdf.updateFreeTextAnnotation',
        'pdf.addRedactAnnotation','pdf.updateRedactAnnotation'].includes(command.kind)) ? 1.7
        : commands.some(command => command.kind === 'pdf.addReplyAnnotation') ? 1.6
        : commands.some(command => command.kind === 'pdf.setPageTabOrder' && command.mode != null) ? 1.5
        : commands.some(command => command.kind === 'pdf.addTextMarkupAnnotation') ? 1.4 : 0;
    if (minimumVersion && Number(effectivePdfVersion(model)) < minimumVersion) {
        const catalog = catalogRef ? pendingDict(catalogRef) : null;
        if (!catalog) throw new Error('PDF annotation version change requires an editable indirect Catalog');
        const version = isPdfRef(catalog.entries.Version) ? pendingValue(catalog.entries.Version) : catalog.entries.Version;
        if (!isPdfName(version) || Number(version.value) < minimumVersion)
            replaceEntries(catalogRef, { ...catalog.entries, Version: name(String(minimumVersion)) });
    }
    return {
        objects: [...objects.values()],
        ...(contentStreams.length ? { contentStreams } : {}),
        ...(Object.keys(trailerEntries).length > 0 ? { trailerEntries } : {}),
    };
}
