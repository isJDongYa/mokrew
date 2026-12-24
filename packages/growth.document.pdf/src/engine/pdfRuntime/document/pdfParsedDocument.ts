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
import type { PdfRefValue, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { analyzePdfDocumentCapabilities, } from './capabilities/pdfCapabilities.js';
import { extractPdfDocumentStructure, } from './pdfDocumentStructure.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { readPdfDocumentContentStreamAst } from './pdfDocumentContentAst.js';
export function createParsedPdfDocumentFromModel(document: PdfDocumentModel) {
    if (!document || typeof document.getPages !== 'function' || !(document.objects instanceof Map)) {
        throw new TypeError('PDF document model is required');
    }
    const pages = document.getPages();
    const version = effectivePdfVersion(document);
    return {
        version,
        objects: document.objects,
        objectSources: document.objectSources,
        objectReferences: document.objectReferences,
        readContentStreamAst: (stream: PdfStreamValue, ref: PdfRefValue | undefined, compatibilityDepth: number) =>
            readPdfDocumentContentStreamAst(document, stream, { ...(ref !== undefined && { ref }), compatibilityDepth }),
        catalog: document.catalog,
        capabilities: analyzePdfDocumentCapabilities(document),
        structure: extractPdfDocumentStructure(document),
        security: document.security,
        pages: pages.map((page) => ({
            pageNumber: page.pageNumber,
            pageRef: page.pageRef,
            dict: page.dict,
            resources: page.resources,
            mediaBox: page.mediaBox,
            cropBox: page.cropBox,
            bleedBox: page.bleedBox,
            trimBox: page.trimBox,
            artBox: page.artBox,
            userUnit: page.userUnit,
            rotation: page.rotation,
            inheritance: page.inheritance,
            contents: page.contents,
        })),
    };
}
