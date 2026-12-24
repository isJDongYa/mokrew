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
import type { PdfDocumentStructureSnapshot } from '../pdfTypes.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { extractPdfCatalogResources } from './pdfCatalogResources.js';
import { extractPdfAcroForm, extractPdfAcroFormFields } from './pdfAcroformStructure.js';
import { extractPdfAttachments } from './pdfAttachmentStructure.js';
import { extractPdfPageAnnotations } from './pdfAnnotationStructure.js';
import { extractPdfAnnotationTabOrders } from './pdfAnnotationTabOrder.js';
import { extractPdfFontStructures } from './pdfFontStructure.js';
import { extractPdfLogicalStructure } from './pdfLogicalStructure.js';
import { extractPdfMetadata, extractPdfObjectMetadata } from './pdfMetadataStructure.js';
import { extractPdfDocumentInfo } from './pdfDocumentInfoStructure.js';
import { extractPdfNamedDestinations } from './pdfDestinationStructure.js';
import { extractPdfNameTrees } from './pdfNameTreeStructure.js';
import { extractPdfObjectIndex } from './pdfObjectIndexStructure.js';
import { extractPdfSyntax } from './pdfDocumentHeader.js';
import { extractPdfOptionalContent } from './pdfOptionalContentStructure.js';
import { extractPdfOutline } from './pdfOutlineStructure.js';
import { pdfDeclaredProfileChecks } from './pdfProfileChecks.js';
import { pdfDocumentPartIndex } from './pdfDocumentPartStructure.js';
import { extractPdfOutputIntents } from './pdfOutputIntentStructure.js';
import { extractPdfOpenDestination } from './pdfPresentationStructure.js';
import { extractPdfPageLabels } from './pdfPageLabelStructure.js';
import { extractPdfStreamFilters } from './pdfStreamFilterStructure.js';
import { effectivePdfViewerSettings, extractPdfViewerPreferences } from './pdfViewerPreferencesStructure.js';
import { pdfStructureActionSnapshot, pdfStructureAdditionalActionsSnapshot } from './pdfActionStructure.js';
export function extractPdfDocumentStructure(document: PdfDocumentModel): PdfDocumentStructureSnapshot {
    const formFields = extractPdfAcroFormFields(document);
    const pageLabels = extractPdfPageLabels(document);
    const namedDestinations = extractPdfNamedDestinations(document);
    const openDestination = extractPdfOpenDestination(document, namedDestinations);
    const openAction = pdfStructureActionSnapshot(document, document.catalog.entries.OpenAction, namedDestinations)
        ?? (openDestination ? { destination: openDestination } : undefined);
    const pageAnnotations = extractPdfPageAnnotations(document, namedDestinations);
    const viewerPreferences = extractPdfViewerPreferences(document);
    const annotationTabOrders = extractPdfAnnotationTabOrders(document, pageAnnotations, viewerPreferences?.direction === 'R2L');
    const metadata = extractPdfMetadata(document);
    const logicalStructure = extractPdfLogicalStructure(document);
    return {
        objectIndex: extractPdfObjectIndex(document),
        syntax: extractPdfSyntax(document),
        streamFilters: extractPdfStreamFilters(document),
        namedDestinations,
        openDestination,
        ...(openAction !== undefined && { openAction }),
        additionalActions: pdfStructureAdditionalActionsSnapshot(document, document.catalog.entries.AA, namedDestinations),
        outline: extractPdfOutline(document, namedDestinations),
        ...pageLabels,
        attachments: extractPdfAttachments(document),
        pageAnnotations,
        annotationTabOrders,
        formFields,
        ...optionalField('acroForm', extractPdfAcroForm(document, formFields)),
        fonts: extractPdfFontStructures(document),
        ...optionalField('metadata', metadata.metadata),
        ...optionalField('documentLanguage', metadata.language),
        profileDeclarations: metadata.declarations,
        profileChecks: pdfDeclaredProfileChecks(document, metadata.declarations, logicalStructure, pageAnnotations),
        objectMetadata: extractPdfObjectMetadata(document),
        documentInfo: extractPdfDocumentInfo(document),
        outputIntents: extractPdfOutputIntents(document),
        ...optionalField('documentParts', pdfDocumentPartIndex(document)?.snapshot),
        catalogResources: extractPdfCatalogResources(document, metadata.declarations.some(entry => entry.family === 'PDF/R')),
        nameTrees: extractPdfNameTrees(document, namedDestinations),
        ...optionalField('optionalContent', extractPdfOptionalContent(document)),
        ...optionalField('logicalStructure', logicalStructure),
        viewerPreferences,
        viewerSettings: effectivePdfViewerSettings(document,viewerPreferences),
    };
}
