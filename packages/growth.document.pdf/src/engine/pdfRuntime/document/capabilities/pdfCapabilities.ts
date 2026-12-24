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
import type { PdfCapabilityIssue, PdfCapabilityReport } from '../../pdfTypes.js';
import type { PdfDocumentModel } from '../pdfDocumentModel.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { addUniqueCapabilityIssue, featureFromCapabilityIssues, } from './pdfCapabilityIssues.js';
import { analyzePdfAnnotationRenderingCapabilities, PDF_ANNOTATION_APPEARANCE_GENERATION_DETAIL, PDF_FORM_WIDGET_APPEARANCE_GENERATION_DETAIL, } from './pdfAnnotationRenderCapabilities.js';
import { analyzePdfPageResourceCapabilities } from './pdfCapabilityResources.js';
import { analyzePdfPageImageResourceCapabilities } from './pdfImageResourceCapabilities.js';
import { analyzePdfStreamFilterCapabilities } from './pdfCapabilityStreams.js';
export function analyzePdfDocumentCapabilities(document: PdfDocumentModel): PdfCapabilityReport {
    const issues: PdfCapabilityIssue[] = [];
    const pages = document.getPages();
    const hasCompressedEntries = Array.from(document.xref.entries.values()).some((entry) => entry.kind === 'compressed');
    const hasObjectStreams = Array.from(document.objects.values()).some((object) => (isPdfStream(object.value) && pdfNameValue(object.value.dict.entries.Type) === 'ObjStm'));
    const hasXrefStream = document.xref.sections.some((section) => section.kind === 'stream');
    const hasHybridXref = document.xref.sections.some((section) => section.source.kind === 'hybrid-reference');
    const hasAcroForm = typeof document.catalog.entries.AcroForm !== 'undefined';
    let hasImageXObjects = false;
    if (typeof document.trailer.entries.Encrypt !== 'undefined' && document.security.decryption.status !== 'authenticated') {
        addUniqueCapabilityIssue(issues, {
            feature: 'encryption',
            status: 'unsupported',
            detail: 'Encrypted documents require a supported Standard Security password before encrypted payloads are available.',
        });
    }
    const annotationRendering = analyzePdfAnnotationRenderingCapabilities(document, pages, issues);
    for (const page of pages) {
        analyzePdfPageResourceCapabilities(document, page, issues);
        hasImageXObjects ||= analyzePdfPageImageResourceCapabilities(document, page, issues).hasImageXObjects;
    }
    const features: PdfCapabilityReport['features'] = {
        documentModel: {
            status: 'supported',
            detail: 'Header, trailer, indirect objects, page tree, and incremental-update object writing use the shared PDF value model.',
        },
        crossReference: {
            status: 'supported',
            detail: hasHybridXref
                ? 'Hybrid-reference xref tables and streams are parsed as one current section before previous sections, with object source and reference indexes.'
                : hasXrefStream
                    ? 'Cross-reference streams and chained previous sections are parsed with object source and reference indexes.'
                    : 'Classic cross-reference tables and chained previous sections are parsed with object source and reference indexes.',
        },
        objectStreams: {
            status: 'supported',
            detail: hasCompressedEntries || hasObjectStreams
                ? 'Compressed object entries are expanded from object streams.'
                : 'No object streams were present in this document.',
        },
        streamFilters: analyzePdfStreamFilterCapabilities(document, issues),
        imageXObjects: featureFromCapabilityIssues(issues, 'image-xobject', hasImageXObjects
            ? 'Image XObject resources are decoded through the native PDF 2.0 image renderer.'
            : 'No Image XObject resources were found.', 'One or more Image XObject resources use pixel, mask, or color models outside the native PDF 2.0 image renderer.'),
        documentOutlines: {
            status: 'supported',
            detail: typeof document.catalog.entries.Outlines !== 'undefined'
                ? 'Document outline trees are extracted from the catalog.'
                : 'No document outline tree was found.',
        },
        embeddedFiles: {
            status: 'supported',
            detail: typeof document.catalog.entries.Names !== 'undefined'
                ? 'Embedded file name trees and file specifications are extracted when present.'
                : 'No catalog name tree was found.',
        },
        encryption: featureFromCapabilityIssues(issues, 'encryption', document.security.decryption.status === 'authenticated'
            ? 'Standard Security Handler payloads were authenticated and decrypted.'
            : 'No Encrypt entry was found in the trailer.', 'Encrypted documents are detected but encrypted payloads are not available without authentication.'),
        annotations: featureFromCapabilityIssues(issues, 'annotations', annotationRendering.hasPageAnnotations
            ? 'Page annotations are either non-painting interaction regions or have renderable appearances.'
            : 'No page annotation arrays were found.', PDF_ANNOTATION_APPEARANCE_GENERATION_DETAIL),
        interactiveForms: featureFromCapabilityIssues(issues, 'interactive-forms', hasAcroForm
            ? annotationRendering.hasFormWidgets
                ? 'Interactive form widget normal appearance streams are available for rendering.'
                : 'AcroForm dictionary was found; no visible widget appearance generation is required.'
            : 'No AcroForm dictionary was found.', PDF_FORM_WIDGET_APPEARANCE_GENERATION_DETAIL),
        optionalContent: {
            status: 'supported',
            detail: typeof document.catalog.entries.OCProperties !== 'undefined'
                ? 'Optional content visibility is rendered from OCG and OCMD default configuration.'
                : 'No OCProperties dictionary was found.',
        },
        logicalStructure: {
            status: 'supported',
            detail: typeof document.catalog.entries.StructTreeRoot !== 'undefined'
                ? 'Tagged PDF StructTree, ParentTree, ClassMap, and IDTree are modeled for render diagnostics.'
                : 'No StructTreeRoot was found.',
        },
    };
    return {
        version: document.header.version,
        features,
        issues,
        summary: {
            supported: Object.values(features).filter((feature) => feature.status === 'supported').length,
            partial: issues.filter((issue) => issue.status === 'partial').length,
            unsupported: issues.filter((issue) => issue.status === 'unsupported').length,
        },
    };
}
