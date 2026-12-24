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
import type { PdfDocumentSnapshot, PdfPreviewSnapshot, PdfRenderResourcesSnapshot } from '../pdfTypes.js';
import { analyzePdfDisplayConformance } from './pdfDisplayConformance.js';
import { mergePdfPreviewTextItems } from './pdfPreviewTextLayer.js';
import { applyPdfPreviewRgbTransfer } from './pdfPreviewRgbTransfer.js';
export function createPdfPreviewSnapshotFromDocumentSnapshot(snapshot: PdfDocumentSnapshot, filePath: string, imageUrlBuilder: (filePath: string, resourceId: string) => string, renderResources: PdfRenderResourcesSnapshot, options: {environmentBonds?:import('../pdfTypes.js').PdfEnvironment; layers?:{usage?:string}; slideObjects?:boolean} = {}): PdfPreviewSnapshot {
    const conformance = analyzePdfDisplayConformance(snapshot);
    const legacyRgbPreview = /^1\.[2-7]$/u.test(snapshot.version ?? '')
        && !options.environmentBonds?.pdfProofSpace && options.layers?.usage !== 'Print';
    return {
        kind: 'pdf-preview',
        syntax: snapshot.syntax,
        astRevision: snapshot.astRevision,
        path: filePath,
        pageCount: snapshot.pageCount,
        pageOffset: snapshot.pageOffset,
        pageLimit: snapshot.pageLimit,
        pageSizes: snapshot.pageSizes,
        pageLabels: snapshot.pageLabels,
        pageLabelRanges: snapshot.pageLabelRanges,
        attachments: snapshot.attachments,
        optionalContent: snapshot.optionalContent,
        layerVisibility: snapshot.layerVisibility,
        namedDestinations: snapshot.namedDestinations,
        outline: snapshot.outline,
        formFields: snapshot.formFields,
        pageLinks: snapshot.pageLinks,
        ...optionalField('annotationIndex', snapshot.annotationIndex),
        annotationTabOrders: snapshot.annotationTabOrders,
        acroForm: snapshot.acroForm,
        documentInfo: snapshot.documentInfo,
        documentMetadata: snapshot.documentMetadata,
        documentLanguage: snapshot.documentLanguage,
        profileDeclarations: snapshot.profileDeclarations,
        profileChecks: snapshot.profileChecks,
        objectMetadata: snapshot.objectMetadata,
        outputIntents: snapshot.outputIntents,
        documentParts: snapshot.documentParts,
        catalogResources: snapshot.catalogResources,
        nameTrees: snapshot.nameTrees,
        logicalStructure: snapshot.logicalStructure,
        metadata: { encrypted: snapshot.metadata.encrypted },
        viewerPreferences: snapshot.viewerPreferences,
        openDestination: snapshot.openDestination,
        openAction: snapshot.openAction,
        additionalActions: snapshot.additionalActions,
        conformance: conformance.conformance,
        renderResources,
        pages: snapshot.pages.map((page) => ({
            pageNumber: page.pageNumber,
            width: page.width,
            height: page.height,
            rotation: page.rotation,
            mediaBox: page.mediaBox,
            cropBox: page.cropBox,
            bleedBox: page.bleedBox,
            trimBox: page.trimBox,
            artBox: page.artBox,
            userUnit: page.userUnit,
            annotations: page.annotations,
            ...(page.astSelection ? { astSelection: page.astSelection } : {}),
            ...(page.measurements ? {measurements:page.measurements} : {}),
            textItems: options.slideObjects ? page.textItems : mergePdfPreviewTextItems(page.textItems),
            ...(page.textBlocks ? {textBlocks:page.textBlocks} : {}),
            readingOrder: page.readingOrder,
            images: page.images
                .filter((image) => image.mimeType.startsWith('image/'))
                .map((image) => ({
                resourceId: image.resourceId,
                occurrenceId: image.occurrenceId,
                name: image.name,
                transform: image.transform,
                inPageResources: image.inPageResources,
                ...(typeof image.paintOrder === 'number' ? { paintOrder:image.paintOrder } : {}),
                ...(image.hitClips!==undefined ? {hitClips:image.hitClips} : {}),
                x: image.editablePlacement?.x ?? image.transform?.[4] ?? 0,
                y: image.editablePlacement?.y ?? image.transform?.[5] ?? 0,
                width: image.editablePlacement?.width ?? Math.abs(image.transform?.[0] ?? image.width),
                height: image.editablePlacement?.height ?? Math.abs(image.transform?.[3] ?? image.height),
                intrinsicWidth: image.width,
                intrinsicHeight: image.height,
                mimeType: image.mimeType,
                filters: image.filters,
                ...(image.bitsPerComponent !== undefined ? { bitsPerComponent: image.bitsPerComponent } : {}),
                ...(image.colorSpace ? { colorSpace: image.colorSpace } : {}),
                ...(image.decode ? { decode: image.decode } : {}),
                ...(image.interpolate !== undefined ? { interpolate: image.interpolate } : {}),
                ...(image.renderingIntent ? { renderingIntent: image.renderingIntent } : {}),
                ...(image.mask ? { mask: image.mask } : {}),
                ...(image.softMask ? { softMask: image.softMask } : {}),
                ...(image.jbig2Globals ? { jbig2Globals: image.jbig2Globals } : {}),
                ...(image.definition ? {definition:image.definition,...optionalField('instanceKey', image.instanceKey)} : {}),
                ...(image.formPath ? {formPath:image.formPath} : {}),
                ...(image.replacementTarget ? {replacementTarget:image.replacementTarget} : {}),
                ...(image.editTarget ? { editTarget: image.editTarget } : {}),
                ...(image.astSelection ? { astSelection: image.astSelection } : {}),
                ...(image.editablePlacement ? { editablePlacement: image.editablePlacement } : {}),
                ...(image.editableCrop ? { editableCrop: image.editableCrop } : {}),
                ...(typeof image.opacity === 'number' ? { opacity: image.opacity } : {}),
                imageUrl: imageUrlBuilder(filePath, image.resourceId),
            })),
            colorTarget:page.colorTarget,
            diagnostics: conformance.pageDiagnostics.get(page.pageNumber) ?? [],
            renderOps: legacyRgbPreview ? applyPdfPreviewRgbTransfer(page.renderOps) : page.renderOps,
            ...(page.pathHits ? {pathHits:page.pathHits} : {}),
            ...(page.formHits ? {formHits:page.formHits} : {}),
            markedContent: page.markedContent,
        })),
    };
}
